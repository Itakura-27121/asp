<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->

<!--#INCLUDE FILE="../tmf310/default_html.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/default_vbs.asp"-->
<% '変数宣言・値セット %>
<%
'************************************************************************
'*  ファイル名  : recipe_csvDownload.asp
'*  機能概要    : 検索処理
'*  備考        : 
'*  更新履歴    : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
	'■変数宣言
	Dim agResult			    '処理結果(True:正常 False:異常)

    Dim searchResult
    Dim xListCnt
    Dim xListTbl()
	
    Dim apRequestDataMap
    Set apRequestDataMap = New RequestDataMap

	'値取得
	apstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Err.Raise 9999, , "Session Timeout"
	End If
    Call csOutputLogTxt(-1, "【調査用】" & "出力したい内容", "Error", "調査用")
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' エラー処理
	'--------------------------------------------------------
	Response.Clear()
	If agResult = false Then
        'ダウンロード可否判定用に件数を戻す
        Response.Write xListCnt
    End If
    
	Response.end
%>

<% 'メイン処理 %>
<%	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名　　: Sub asMeisai_Search_ajaxMain()
'*  機能概要　: データ取得処理を実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    
    agResult = false
    xListCnt = -1
	
    '--------------------------------------------------
    ' 表示データを取得(レコードセット)
    '--------------------------------------------------
    If Not afSelectMeisai_Data() Then
        Exit Sub
    End If

    '--------------------------------------------------
    ' 出力件数のチェック
    '--------------------------------------------------
    If Cbool(Request("hidExecuteChk")) Then
        Exit Sub
    End If
    If xListCnt=0 Then
        Exit Sub
    End If
    '最大件数オーバー
    If xListCnt > P_CON_CSVOUTPUT_MAXRECORDS Then
        Exit Sub
    End If

    '--------------------------------------------------
    ' ダウンロードデータを取得
    '--------------------------------------------------
    If Not afSet_DownLoadFile() Then Exit Sub

    agResult = True
End Sub
%>

<%
Function afSet_DownLoadFile()
'************************************************************************
'*	関数名		: afSet_DownLoadFile 
'*	機能概要	: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*	引数		: 無し
'*	備考		:
'*  更新履歴    : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    Dim xHed
    Dim xIdx
    Dim xCol
	Dim xBuf
	Dim xSub
	xBuf = ""
	xSub = ""

    afSet_DownLoadFile = false 

    'ﾀﾞｳﾝﾛｰﾄﾞ
	Response.Expires = 0
	Response.Buffer = true
	Response.Clear
	'HTTPヘッダ
	Response.AddHeader "Content-Disposition","filename=recipe.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=x-sjis"
	Response.ContentType = "application/x-download"

    '--------------------------------------------------
    ' 出力
    '--------------------------------------------------
	'ヘッダ部データ取得
    xHed = "企業CD,ﾚｼﾋﾟ設定単位,業態店舗CD,ﾒﾆｭｰ半製品区分,登録ﾓｰﾄﾞ,予約日,ﾒﾆｭｰCD,食材CD,使用数量,発注制御区分,原価更新区分,ﾚｼﾋﾟ登録量"
  
    'ヘッダ出力
    Response.Write xHed
    Response.Write VbNewLine

    For xCol = 0 To UBound(xListTbl, 2) 
        xBuf = ""
        xBuf = xBuf & xListTbl(0, xCol) & ","
        xBuf = xBuf & xListTbl(1, xCol) & ","
        xBuf = xBuf & xListTbl(2, xCol) & ","
        xBuf = xBuf & xListTbl(3, xCol) & ","
        xBuf = xBuf & xListTbl(4, xCol) & ","
        xBuf = xBuf & xListTbl(5, xCol) & ","
        xBuf = xBuf & xListTbl(6, xCol) & ","
        xBuf = xBuf & xListTbl(7, xCol) & ","
        xBuf = xBuf & xListTbl(8, xCol) & ","
        xBuf = xBuf & xListTbl(9, xCol) & ","
        xBuf = xBuf & xListTbl(10, xCol) & ","
        xBuf = xBuf & xListTbl(11, xCol) 

        Response.Write xBuf
        Response.Write VbNewLine
    Next
    
    Response.flush
    afSet_DownLoadFile = true 
     	
End Function
%>


<%
Function afGetConditionFromScreen(ByVal mode)
'************************************************************************
'*  関数名　　: Sub afGetConditionFromScreen()
'*  機能概要　: 画面からのSQL抽出条件を取得
'*  引数　　　: mode : 0(業態)　or　1(店舗)
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    Dim xSql
    xSql = ""

    'メニュー部門条件/メニューグループ条件
    If Trim(CStr(Request("hidMenuGroupList"))) <> "0" OR Trim(CStr(Request("hidMenuBumonList"))) <> "0" Then
        If Clng(mode) = 0 Then
            xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ部門 BUMON WITH(NOLOCK) "
            xSql = xSql & " ON BUMON.企業CD = MENU.企業CD "
            xSql = xSql & " AND BUMON.業態CD = MENU.業態CD "
        Else
            xSql = xSql & " INNER JOIN M_店舗ﾒﾆｭｰ部門 BUMON WITH(NOLOCK) "
            xSql = xSql & " ON BUMON.企業CD = MENU.企業CD "
            xSql = xSql & " AND BUMON.店舗CD = MENU.店舗CD "
        End If 
        xSql = xSql & " AND BUMON.ﾒﾆｭｰ部門CD = MENU.ﾒﾆｭｰ部門CD "
        'メニューグループ条件
        If Trim(CStr(Request("hidMenuGroupList"))) <> "0" Then
            xSql = xSql & " AND BUMON.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IN (" & Trim(CStr(Request("hidMenuGroupList"))) & ")"
        End If
        'メニュー部門条件
        If Trim(CStr(Request("hidMenuBumonList"))) <> "0" Then
            xSql = xSql & " AND BUMON.ﾒﾆｭｰ部門CD IN (" & Trim(CStr(Request("hidMenuBumonList"))) & ")"
        End If
    End If

    'メニュー分類1
    If Trim(CStr(Request("hidMenuBunrui1List"))) <> "0" Then
        xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ分類選択 BUNRUI1 WITH(NOLOCK) "
        xSql = xSql & " ON BUNRUI1.ﾒﾆｭｰ分類区分 = 1 "
	    xSql = xSql & " AND BUNRUI1.ﾒﾆｭｰ分類CD IN(" & Trim(CStr(Request("hidMenuBunrui1List"))) & ")"
        If Clng(mode) = 0 Then
            xSql = xSql & " AND ((BUNRUI1.KEY区分 IN (0,2) AND RECIPEMST.ﾚｼﾋﾟ区分 IN (0,1)) "
            xSql = xSql & "   OR (BUNRUI1.KEY区分=1 AND RECIPEMST.ﾚｼﾋﾟ区分=2)) "
        	xSql = xSql & " AND MENU.業態CD = BUNRUI1.KEYCD "
        Else
            xSql = xSql & " AND BUNRUI1.KEY区分 IN (1,2) "
        	xSql = xSql & " AND MENU.店舗CD = BUNRUI1.KEYCD "
        End If
	    xSql = xSql & " AND MENU.企業CD = BUNRUI1.企業CD "
	    xSql = xSql & " AND MENU.ﾒﾆｭｰCD = BUNRUI1.ﾒﾆｭｰCD "
    End If
    'メニュー分類2
    If Trim(CStr(Request("hidMenuBunrui2List"))) <> "0" Then
        xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ分類選択 BUNRUI2 WITH(NOLOCK) "
        xSql = xSql & " ON BUNRUI2.ﾒﾆｭｰ分類区分 = 2 "
	    xSql = xSql & " AND BUNRUI2.ﾒﾆｭｰ分類CD IN(" & Trim(CStr(Request("hidMenuBunrui2List"))) & ")"
        If Clng(mode) = 0 Then
            xSql = xSql & " AND ((BUNRUI2.KEY区分 IN (0,2) AND RECIPEMST.ﾚｼﾋﾟ区分 IN (0,1)) "
            xSql = xSql & "   OR (BUNRUI2.KEY区分=1 AND RECIPEMST.ﾚｼﾋﾟ区分=2)) "
            xSql = xSql & " AND MENU.業態CD = BUNRUI2.KEYCD "
        Else
            xSql = xSql & " AND BUNRUI2.KEY区分 IN (1,2) "
            xSql = xSql & " AND MENU.店舗CD = BUNRUI2.KEYCD "
        End If
	    xSql = xSql & " AND MENU.企業CD = BUNRUI2.企業CD "
	    xSql = xSql & " AND MENU.ﾒﾆｭｰCD = BUNRUI2.ﾒﾆｭｰCD "
    End If

    afGetConditionFromScreen = xSql
       
End Function
%>
<%
Function afCommonWhereCondition(Byval xParameterList)
'************************************************************************
'*  関数名　　: Sub afCommonWhereCondition()
'*  機能概要　: 共通Where句
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************

    Dim xSql
    xSql = ""
    xSql = xSql & " WHERE LIST.企業CD= ? "
    Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
    xSql = xSql & " AND LIST.SESSIONID= ? "
    Call xParameterList.AddVarchar(apstrSessionID,20)                       'SESSONID
    xSql = xSql & " AND LIST.作成日時= ? "
    Call xParameterList.AddVarchar(Trim(CStr(Request("hidSyoriTime"))),19)  '作成日時

    'メニューコード条件
	Select Case Clng(Request("hidMenuCodeSearchKbn"))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
            If Trim(CStr(Request("txtMenuCodeFrom"))) <> "" Then
                xSql = xSql & " AND MENU.ﾒﾆｭｰCD = '" & Trim(CStr(Request("txtMenuCodeFrom"))) & "'"
            End If 
        Case P_CON_SEARCH_KUBUN_CODE_MULTI
            If Trim(CStr(Request("hidMenuCodeMulti"))) <> "" Then
                xSql = xSql & " AND MENU.ﾒﾆｭｰCD IN (" & afConvertVarcharCSV(Trim(Request("hidMenuCodeMulti"))) & ")"
            End If
        Case P_CON_SEARCH_KUBUN_CODE_FORWARD
            If Trim(CStr(Request("txtMenuCodeFrom"))) <> "" Then
                xSql = xSql & " AND MENU.ﾒﾆｭｰCD like '" & Trim(CStr(Request("txtMenuCodeFrom"))) & "%'"
            End If
        Case P_CON_SEARCH_KUBUN_CODE_RANGE
            If Trim(CStr(Request("txtMenuCodeFrom"))) <> "" AND Trim(CStr(Request("txtMenuCodeTo"))) <> "" Then
                xSql = xSql & " AND MENU.ﾒﾆｭｰCD BETWEEN "
                xSql = xSql & " '" & Trim(CStr(Request("txtMenuCodeFrom"))) & "' AND "
                xSql = xSql & " '" & Trim(CStr(Request("txtMenuCodeTo"))) & "'"
            ElseIf Trim(CStr(Request("txtMenuCodeFrom"))) <> "" AND Trim(CStr(Request("txtMenuCodeTo"))) = "" Then
                xSql = xSql & " AND MENU.ﾒﾆｭｰCD >= "
                xSql = xSql & " '" & Trim(CStr(Request("txtMenuCodeFrom"))) & "'"
            ElseIf Trim(CStr(Request("txtMenuCodeFrom"))) = "" AND Trim(CStr(Request("txtMenuCodeTo"))) <> "" Then
                xSql = xSql & " AND MENU.ﾒﾆｭｰCD <= "
                xSql = xSql & " '" & Trim(CStr(Request("txtMenuCodeTo"))) & "'"
            End If
    End Select
    'メニュー名称
    If Trim(CStr(Request("hidSearchMenuNm"))) <> "" Then
        xSql = xSql & " AND MENU.ﾒﾆｭｰ名称 LIKE '%" & apRequestDataMap.GetStr("hidSearchMenuNm") & "%'"
    End If
    '対象日
    xSql = xSql & " AND '" & request("hidTaisyoDate") & "'"                 
    xSql = xSql & " BETWEEN MENU.予約日 AND MENU.終了日"

    afCommonWhereCondition = xSql
End Function
%>
<%
Function afGetConditionFromScreenSyokzai_GYOTAITENPO(ByVal mode, ByRef xParameterList)
'************************************************************************
'*  関数名　　: Sub afGetConditionFromScreenSyokzai_GYOTAITENPO()
'*  機能概要　: 画面からのSQL抽出条件を取得
'*  引数　　　: mode : 0(業態)　or　1(店舗)
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    Dim xSql
    xSql = ""

    If Trim(CStr(Request("hidSyokuzaiShiteiCd"))) = "" _
        And Trim(CStr(Request("txtSyokuzaiCodeFrom"))) = "" _
        And Trim(CStr(Request("hidSyokuzaiCodeMulti"))) = "" _
        And Trim(CStr(Request("txtSyokuzaiCodeFrom"))) = "" _
        And Trim(CStr(Request("txtSyokuzaiCodeTo"))) = "" _
        And apRequestDataMap.GetStr("hidSearchSyokuzaiNm") = "" Then
        afGetConditionFromScreenSyokzai_GYOTAITENPO = ""
        Exit Function
    End if 

    xSql = xSql & " INNER JOIN ( "
    
    If Clng(mode) = 0 Then
        xSql = xSql & " SELECT MENU.企業CD, MENU.ﾒﾆｭｰCD, MENU.業態CD"
        xSql = xSql & "     FROM M_ﾒﾆｭｰ MENU WITH(NOLOCK) "
        xSql = xSql & " INNER JOIN M_ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
        xSql = xSql & " ON MENU.企業CD = RECIPEMST.企業CD "
        xSql = xSql & "     AND MENU.業態CD = RECIPEMST.業態CD "
        xSql = xSql & "     AND MENU.ﾒﾆｭｰCD = RECIPEMST.ﾒﾆｭｰCD "
        xSql = xSql & " LEFT JOIN M_企業食材 MS WITH(NOLOCK) "
        xSql = xSql & " ON MS.企業CD = RECIPEMST.企業CD "
        xSql = xSql & "     AND MS.企業食材CD = RECIPEMST.食材CD "    
        xSql = xSql & " INNER JOIN WTM_ﾚｼﾋﾟ業態店舗明細 LIST WITH(NOLOCK) "
        xSql = xSql & "     ON LIST.企業CD = MENU.企業CD " 
    	xSql = xSql & " AND LIST.業態CD = MENU.業態CD  "
    	xSql = xSql & " AND LIST.店舗CD = 0  "
    Else
        xSql = xSql & " SELECT MENU.企業CD, MENU.ﾒﾆｭｰCD, MENU.店舗CD"
        xSql = xSql & "     FROM M_店舗ﾒﾆｭｰ  MENU WITH(NOLOCK) "
        xSql = xSql & " INNER JOIN M_店舗ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
        xSql = xSql & " ON MENU.企業CD = RECIPEMST.企業CD "
        xSql = xSql & "     AND MENU.店舗CD = RECIPEMST.店舗CD "
        xSql = xSql & "     AND MENU.ﾒﾆｭｰCD = RECIPEMST.ﾒﾆｭｰCD "
        xSql = xSql & " LEFT JOIN M_企業食材 MS WITH(NOLOCK) "
        xSql = xSql & " ON MS.企業CD = RECIPEMST.企業CD "
        xSql = xSql & "     AND MS.企業食材CD = RECIPEMST.食材CD "
        xSql = xSql & " INNER JOIN WTM_ﾚｼﾋﾟ業態店舗明細 LIST WITH(NOLOCK) "
        xSql = xSql & "     ON  LIST.企業CD = MENU.企業CD " 
        xSql = xSql & "     AND LIST.店舗CD = MENU.店舗CD " 
    End If
    xSql = xSql & afCommonWhereCondition(xParameterList)

    '食材名称
    If apRequestDataMap.GetStr("hidSearchSyokuzaiNm") <> "" Then
        xSql = xSql & " AND MS.企業食材名称 LIKE '%" & apRequestDataMap.GetStr("hidSearchSyokuzaiNm") & "%'"
    End If
    '食材指定(食材コード)
    If Trim(CStr(Request("hidSyokuzaiShiteiCd"))) <> "" Then
        xSql = xSql & " AND RECIPEMST.食材CD = '" & Trim(CStr(Request("hidSyokuzaiShiteiCd"))) & "'"
    End If
    '食材コード条件
	Select Case CLng(Request("hidSyokuzaiCodeSearchKbn"))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
            If Trim(CStr(Request("txtSyokuzaiCodeFrom"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD = '" & Trim(CStr(Request("txtSyokuzaiCodeFrom"))) & "'"
            End If 
        Case P_CON_SEARCH_KUBUN_CODE_MULTI
            If Trim(CStr(Request("hidSyokuzaiCodeMulti"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD IN (" & afConvertVarcharCSV(Trim(Request("hidSyokuzaiCodeMulti"))) & ")"
            End If
        Case P_CON_SEARCH_KUBUN_CODE_FORWARD
            If Trim(CStr(Request("txtSyokuzaiCodeFrom"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD like '" & Trim(CStr(Request("txtSyokuzaiCodeFrom"))) & "%'"
            End If
        Case P_CON_SEARCH_KUBUN_CODE_RANGE
            If Trim(CStr(Request("txtSyokuzaiCodeFrom"))) <> "" AND Trim(CStr(Request("txtSyokuzaiCodeTo"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD BETWEEN "
                xSql = xSql & " '" & Trim(CStr(Request("txtSyokuzaiCodeFrom"))) & "' AND "
                xSql = xSql & " '" & Trim(CStr(Request("txtSyokuzaiCodeTo"))) & "'"
            ElseIf Trim(CStr(Request("txtSyokuzaiCodeFrom"))) <> "" AND Trim(CStr(Request("txtSyokuzaiCodeTo"))) = "" Then
                xSql = xSql & " AND RECIPEMST.食材CD >= "
                xSql = xSql & " '" & Trim(CStr(Request("txtSyokuzaiCodeFrom"))) & "'"
            ElseIf Trim(CStr(Request("txtSyokuzaiCodeFrom"))) = "" AND Trim(CStr(Request("txtSyokuzaiCodeTo"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD <= "
                xSql = xSql & " '" & Trim(CStr(Request("txtSyokuzaiCodeTo"))) & "'"
            End If
    End Select
    If Clng(mode) = 0 Then
        xSql = xSql & " GROUP BY MENU.企業CD, MENU.ﾒﾆｭｰCD, MENU.業態CD "
    Else 
        xSql = xSql & " GROUP BY MENU.企業CD, MENU.ﾒﾆｭｰCD, MENU.店舗CD "
    End If
    xSql = xSql & " ) MSCONDITION "
    xSql = xSql & " ON MSCONDITION.企業CD = LIST.企業CD "
    If Clng(mode) = 0 Then
    	xSql = xSql & " AND MSCONDITION.業態CD = LIST.業態CD "
    Else
    	xSql = xSql & " AND MSCONDITION.店舗CD = LIST.店舗CD "
    End if
	xSql = xSql & " AND MSCONDITION.ﾒﾆｭｰCD = MENU.ﾒﾆｭｰCD "
    afGetConditionFromScreenSyokzai_GYOTAITENPO = xSql
       
End Function
%>

<%
Function afGetConditionFromScreenSyokzai_MULTI(ByVal mode, ByRef xParameterList)
'************************************************************************
'*  関数名　　: Sub afGetConditionFromScreenSyokzai_MULTI()
'*  機能概要　: 画面からのSQL抽出条件を取得
'*  引数　　　: mode : 0(業態)　or　1(店舗)
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    Dim xSql
    xSql = ""

    If Trim(CStr(Request("hidSyokuzaiShiteiCd"))) = "" _
        And Trim(CStr(Request("txtSyokuzaiCodeFrom"))) = "" _
        And Trim(CStr(Request("hidSyokuzaiCodeMulti"))) = "" _
        And Trim(CStr(Request("txtSyokuzaiCodeFrom"))) = "" _
        And Trim(CStr(Request("txtSyokuzaiCodeTo"))) = "" _
        And apRequestDataMap.GetStr("hidSearchSyokuzaiNm") = "" Then
        afGetConditionFromScreenSyokzai_MULTI = afCommonWhereCondition(xParameterList)
        Exit Function
    End if 

    If Clng(mode) = 0 Then
	    xSql = xSql & " INNER JOIN M_ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
	    xSql = xSql & " ON RECIPEMST.企業CD = ? "
        Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
	    xSql = xSql & " AND RECIPEMST.業態CD = MENU.業態CD "
	    xSql = xSql & " AND RECIPEMST.ﾒﾆｭｰCD = MENU.ﾒﾆｭｰCD "
        xSql = xSql & " LEFT JOIN M_企業食材 MS WITH(NOLOCK) "
	    xSql = xSql & " ON MS.企業CD = RECIPEMST.企業CD "
	    xSql = xSql & " AND MS.企業食材CD = RECIPEMST.食材CD "
    Else
		xSql = xSql & " INNER JOIN M_店舗ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
		xSql = xSql & " ON RECIPEMST.企業CD = ? "
        Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
		xSql = xSql & " AND RECIPEMST.店舗CD = MENU.店舗CD "
		xSql = xSql & " AND RECIPEMST.ﾒﾆｭｰCD = MENU.ﾒﾆｭｰCD "
        xSql = xSql & " LEFT JOIN M_企業食材 MS WITH(NOLOCK) "
        xSql = xSql & " ON MS.企業CD = RECIPEMST.企業CD "
        xSql = xSql & " AND MS.企業食材CD = RECIPEMST.食材CD "
    End If

    xSql = xSql & afCommonWhereCondition(xParameterList)	
    If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_GYOTAI AND _
        Trim(CStr(Request("hidSelGyotaiList"))) <> "0" Then
        xSql = xSql & " AND MENU.業態CD IN(" & Trim(CStr(Request("hidSelGyotaiList"))) & ")"
    End If

    '食材名称
    If apRequestDataMap.GetStr("hidSearchSyokuzaiNm") <> "" Then
        xSql = xSql & " AND MS.企業食材名称 LIKE '%" & apRequestDataMap.GetStr("hidSearchSyokuzaiNm") & "%'"
    End If

    '食材指定(食材コード)
    If Trim(CStr(Request("hidSyokuzaiShiteiCd"))) <> "" Then
        xSql = xSql & " AND RECIPEMST.食材CD = '" & Trim(CStr(Request("hidSyokuzaiShiteiCd"))) & "'"
    End If
    '食材コード条件
	Select Case CLng(Request("hidSyokuzaiCodeSearchKbn"))
		Case P_CON_SEARCH_KUBUN_CODE_SINGLE
            If Trim(CStr(Request("txtSyokuzaiCodeFrom"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD = '" & Trim(CStr(Request("txtSyokuzaiCodeFrom"))) & "'"
            End If 
        Case P_CON_SEARCH_KUBUN_CODE_MULTI
            If Trim(CStr(Request("hidSyokuzaiCodeMulti"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD IN (" & afConvertVarcharCSV(Trim(Request("hidSyokuzaiCodeMulti"))) & ")"
            End If
        Case P_CON_SEARCH_KUBUN_CODE_FORWARD
            If Trim(CStr(Request("txtSyokuzaiCodeFrom"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD like '" & Trim(CStr(Request("txtSyokuzaiCodeFrom"))) & "%'"
            End If
        Case P_CON_SEARCH_KUBUN_CODE_RANGE
            If Trim(CStr(Request("txtSyokuzaiCodeFrom"))) <> "" AND Trim(CStr(Request("txtSyokuzaiCodeTo"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD BETWEEN "
                xSql = xSql & " '" & Trim(CStr(Request("txtSyokuzaiCodeFrom"))) & "' AND "
                xSql = xSql & " '" & Trim(CStr(Request("txtSyokuzaiCodeTo"))) & "'"
            ElseIf Trim(CStr(Request("txtSyokuzaiCodeFrom"))) <> "" AND Trim(CStr(Request("txtSyokuzaiCodeTo"))) = "" Then
                xSql = xSql & " AND RECIPEMST.食材CD >= "
                xSql = xSql & " '" & Trim(CStr(Request("txtSyokuzaiCodeFrom"))) & "'"
            ElseIf Trim(CStr(Request("txtSyokuzaiCodeFrom"))) = "" AND Trim(CStr(Request("txtSyokuzaiCodeTo"))) <> "" Then
                xSql = xSql & " AND RECIPEMST.食材CD <= "
                xSql = xSql & " '" & Trim(CStr(Request("txtSyokuzaiCodeTo"))) & "'"
            End If
    End Select

    xSql = xSql & " GROUP BY LIST.企業CD, MENU.業態CD "
    If Clng(mode) = 1 Then
        xSql = xSql & " , MENU.店舗CD "
    End If
    xSql = xSql & " , MENU.新予約日, MENU.予約日, MENU.ﾒﾆｭｰCD " 
 
    afGetConditionFromScreenSyokzai_MULTI = xSql
       
End Function
%>

<%
Function afConvertVarcharCSV(csv)
'************************************************************************
'*  関数名　　: Sub afConvertVarcharCSV()
'*  機能概要　: CSVをシングルコーテション書式に変換
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    afConvertVarcharCSV = ""
    Dim xValue
    xValue = Split(csv,",")
    Dim i 
    For i = 0 To UBound(xValue)
        afConvertVarcharCSV = afConvertVarcharCSV + "'" + xValue(i) + "',"
    Next 
    If i <> 0 then
        afConvertVarcharCSV = Left(afConvertVarcharCSV,Len(afConvertVarcharCSV)-1)
    End If
End Function
%>

<% '表示ﾃﾞｰﾀ取得 %>
<%
Function afSelectMeisai_Data()
'************************************************************************
'*  関数名      : Function afSelectMeisai_Data()
'*  機能概要    : 表示データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    afSelectMeisai_Data = False
    'WTM_ﾚｼﾋﾟ業態店舗明細
    If CLng(Trim(CStr(Request("hidPhaseDL")))) = P_CON_SHORI_MODE_MEISAI_GYOTAITENPO	then
        afSelectMeisai_Data = afSelectMeisai_SHORI_MODE_MEISAI_GYOTAITENPO
    'WTM_ﾚｼﾋﾟ複数明細
    ElseIf CLng(Trim(CStr(Request("hidPhaseDL")))) = P_CON_SHORI_MODE_MEISAI_MULTI Then
        afSelectMeisai_Data = afSelectMeisai_SHORI_MODE_MEISAI_MULTI
    'WTM_ﾚｼﾋﾟ単一明細
    ElseIf CLng(Trim(CStr(Request("hidPhaseDL")))) = P_CON_SHORI_MODE_MEISAI_TANITU Then
        'ﾚｼﾋﾟﾒﾆｭｰ
        If CLng(Trim(CStr(Request("hidMenuPhase")))) = P_CON_SHORI_MODE_MENU Then
            afSelectMeisai_Data = afSelectMeisai_SHORI_MODE_MEISAI_TANITU
        '半製品ﾒﾆｭｰ
        Else
            afSelectMeisai_Data = afSelectMeisai_SHORI_MODE_HANSEIHIN
        End If

    End if

End Function
%>

<%
Function afSelectMeisai_SHORI_MODE_HANSEIHIN()
'************************************************************************
'*  関数名      : afSelectMeisai_SHORI_MODE_HANSEIHIN
'*  機能概要    : WTM_ﾚｼﾋﾟ単一明細からCSVダウンロードデータ抽出(半製品)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*	備考		: 本関数に修正が発生した場合、以下にも修正が必要になる場合があります。
'*	              (検索処理)meisai_ajax_search.asp afCreateWkTanitu
'*  更新履歴    : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    afSelectMeisai_SHORI_MODE_HANSEIHIN = false

    xSql = ""
    Set xParameterList = New ParameterList
    If CLng(Request("hidHanseihinRecipeTani")) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then

        xSql = xSql & " SELECT  "
        xSql = xSql & " LIST.企業CD 企業CD "
        xSql = xSql & " ,RECIPEMST.ﾚｼﾋﾟ区分 ﾚｼﾋﾟ設定単位 "
        xSql = xSql & " ,RECIPEMST.業態CD 業態店舗CD "
        xSql = xSql & " ,RECIPEMST.ﾒﾆｭｰ区分 ﾒﾆｭｰ半製品区分 "
        xSql = xSql & " , CASE  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 0  "
        xSql = xSql & "     THEN 1  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2  "
        xSql = xSql & "     THEN 2  "
        xSql = xSql & "     ELSE ''  "
        xSql = xSql & "     END 登録ﾓｰﾄﾞ "
        xSql = xSql & " , CASE  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2 AND SYOKUZAI.新半製品開始日 <> '9999/99/99'  "
        xSql = xSql & "     AND SYOKUZAI.新半製品開始日 <> ''  "
        xSql = xSql & "     THEN SYOKUZAI.新半製品開始日  "
        xSql = xSql & "     WHEN SYOKUZAI.半製品取扱開始日 <> '0000/00/00'  "
        xSql = xSql & "     THEN SYOKUZAI.半製品取扱開始日  "
        xSql = xSql & "     ELSE '' END 予約日 "
        xSql = xSql & " ,RECIPEMST.ﾒﾆｭｰCD "
        xSql = xSql & " , '[' + RECIPEMST.食材CD + ']' 食材CD "
        xSql = xSql & " ,RECIPEMST.ﾚｼﾋﾟ登録数使用数量 使用数量 "
        xSql = xSql & " ,RECIPEMST.発注制御区分 "
        xSql = xSql & " ,0 原価更新区分 "
        xSql = xSql & " ,RECIPEMST.ﾚｼﾋﾟ登録数 レシピ登録量 "
        xSql = xSql & " FROM WTM_ﾚｼﾋﾟ単一明細 LIST WITH(NOLOCK) "
        xSql = xSql & " INNER JOIN M_ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
        xSql = xSql & " ON LIST.企業CD=RECIPEMST.企業CD "
        xSql = xSql & " AND LIST.業態CD=RECIPEMST.業態CD "
        xSql = xSql & " AND LIST.コード=RECIPEMST.ﾒﾆｭｰCD "
        xSql = xSql & " AND RECIPEMST.ﾒﾆｭｰ区分=1 "
        xSql = xSql & " AND RECIPEMST.ﾚｼﾋﾟ区分=3 "
        xSql = xSql & " INNER JOIN M_企業食材 SYOKUZAI WITH(NOLOCK) "
        xSql = xSql & " ON LIST.企業CD=SYOKUZAI.企業CD "
        xSql = xSql & " AND LIST.コード=SYOKUZAI.企業食材CD  "
        xSql = xSql & " AND SYOKUZAI.半製品区分 = 1  "
        xSql = xSql & " WHERE LIST.企業CD= ? "
        Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
        xSql = xSql & " AND LIST.SESSIONID= ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)                       'SESSONID
        xSql = xSql & " AND LIST.作成日時= ? "
        Call xParameterList.AddVarchar(Trim(CStr(Request("hidSyoriTime"))),19)  '作成日時
    Else 
        xSql = xSql & " SELECT  "
        xSql = xSql & "  LIST.企業CD 企業CD "
        xSql = xSql & " ,2 ﾚｼﾋﾟ設定単位 "
        xSql = xSql & " ,RECIPEMST.店舗CD 業態店舗CD "
        xSql = xSql & " ,RECIPEMST.ﾒﾆｭｰ区分 ﾒﾆｭｰ半製品区分 "
        xSql = xSql & " , CASE  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 0  "
        xSql = xSql & "     THEN 1  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2  "
        xSql = xSql & "     THEN 2  "
        xSql = xSql & "     ELSE ''  "
        xSql = xSql & "     END 登録ﾓｰﾄﾞ "
        xSql = xSql & " , CASE  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2 AND SYOKUZAI.新半製品開始日 <> '9999/99/99'  "
        xSql = xSql & "     AND SYOKUZAI.新半製品開始日 <> ''  "
        xSql = xSql & "     THEN SYOKUZAI.新半製品開始日  "
        xSql = xSql & "     WHEN SYOKUZAI.半製品取扱開始日 <> '0000/00/00'  "
        xSql = xSql & "     THEN SYOKUZAI.半製品取扱開始日  "
        xSql = xSql & "     ELSE '' END 予約日 "
        xSql = xSql & " ,RECIPEMST.ﾒﾆｭｰCD "
        xSql = xSql & " , '[' + RECIPEMST.食材CD + ']' 食材CD "
        xSql = xSql & " ,RECIPEMST.ﾚｼﾋﾟ登録数使用数量 使用数量 "
        xSql = xSql & " ,RECIPEMST.発注制御区分 "
        xSql = xSql & " ,0 原価更新区分 "
        xSql = xSql & " ,RECIPEMST.ﾚｼﾋﾟ登録数 レシピ登録量 "
        xSql = xSql & " FROM WTM_ﾚｼﾋﾟ単一明細 LIST WITH(NOLOCK) "
        xSql = xSql & " INNER JOIN M_店舗ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
        xSql = xSql & " ON LIST.企業CD=RECIPEMST.企業CD "
        xSql = xSql & " AND LIST.店舗CD=RECIPEMST.店舗CD "
        xSql = xSql & " AND LIST.コード=RECIPEMST.ﾒﾆｭｰCD "
        xSql = xSql & " AND RECIPEMST.ﾒﾆｭｰ区分=1 "
        xSql = xSql & " INNER JOIN M_企業食材 SYOKUZAI WITH(NOLOCK) "
        xSql = xSql & " ON LIST.企業CD=SYOKUZAI.企業CD "
        xSql = xSql & " AND LIST.コード=SYOKUZAI.企業食材CD  "
        xSql = xSql & " AND SYOKUZAI.半製品区分 = 1  "
        xSql = xSql & " WHERE LIST.企業CD= ? "
        Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
        xSql = xSql & " AND LIST.SESSIONID= ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)                       'SESSONID
        xSql = xSql & " AND LIST.作成日時= ? "
        Call xParameterList.AddVarchar(Trim(CStr(Request("hidSyoriTime"))),19)  '作成日時
    End If
    xSql = xSql & " ORDER BY ﾚｼﾋﾟ設定単位,業態店舗CD,ﾒﾆｭｰCD,登録ﾓｰﾄﾞ "

	'コマンドオブジェクト取得
On Error Resume Next    'Require For Download. （ダウンロード処理のため必要）

    'SQL発行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xListTbl, "afSelectMeisai_SHORI_MODE_HANSEIHIN(recipe_csvDownload.asp)", apstrLogName, False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afSelectMeisai_SHORI_MODE_HANSEIHIN = True
    Case SQL_DATA_NONE
        afSelectMeisai_SHORI_MODE_HANSEIHIN = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select

    Set xParameterList = Nothing

End Function
%>

<%
Function afSelectMeisai_SHORI_MODE_MEISAI_MULTI()
'************************************************************************
'*  関数名      : afSelectMeisai_SHORI_MODE_MEISAI_MULTI
'*  機能概要    : WTM_ﾚｼﾋﾟ複数明細からCSVダウンロードデータ抽出
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*	備考		: 本関数に修正が発生した場合、以下にも修正が必要になる場合があります。
'*	              (検索処理)meisai_ajax_search.asp afCreateWkMulti
'*  更新履歴    : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    afSelectMeisai_SHORI_MODE_MEISAI_MULTI = false

    xSql = ""
    Set xParameterList = New ParameterList
    xSql = xSql & " SELECT "
    xSql = xSql & "   A.企業CD "
    If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_GYOTAI Then
        xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ区分 ﾚｼﾋﾟ設定単位 "
        xSql = xSql & "   , CASE "
        xSql = xSql & "     WHEN RECIPEMST.ﾚｼﾋﾟ区分=0 OR RECIPEMST.ﾚｼﾋﾟ区分 = 1 THEN RECIPEMST.業態CD  "
	    xSql = xSql & "     ELSE 0 END 業態店舗CD "
    Else
        xSql = xSql & "   , 2 ﾚｼﾋﾟ設定単位 "
        xSql = xSql & "   , RECIPEMST.店舗CD 業態店舗CD "
    End if
    xSql = xSql & "   , RECIPEMST.ﾒﾆｭｰ区分 ﾒﾆｭｰ半製品区分 "
    xSql = xSql & "   , CASE  "
    xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 0  "
    xSql = xSql & "     THEN 1  "
    xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2  "
    xSql = xSql & "     THEN 2  "
    xSql = xSql & "     ELSE ''  "
    xSql = xSql & "     END 登録ﾓｰﾄﾞ "
    xSql = xSql & "   ,CASE  "
    xSql = xSql & "      WHEN RECIPEMST.新旧区分 = 2 AND A.新予約日 <> '9999/99/99' "
    xSql = xSql & "      THEN A.新予約日 "
    xSql = xSql & "      WHEN A.予約日 <> '0000/00/00' "
    xSql = xSql & "      THEN A.予約日 "
    xSql = xSql & "      ELSE '' END 予約日 "
    xSql = xSql & "   , A.ﾒﾆｭｰCD ﾒﾆｭｰCD "
    xSql = xSql & "   , '[' + RECIPEMST.食材CD + ']' 食材CD "
    xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ登録数使用数量 使用数量 "
    xSql = xSql & "   , RECIPEMST.発注制御区分 発注制御区分 "
    xSql = xSql & "   , 0 原価更新区分 "
    xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ登録数 レシピ登録量  "
    xSql = xSql & " FROM "
    xSql = xSql & "   (  "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       LIST.企業CD 企業CD "
    xSql = xSql & "       , MENU.業態CD "
	If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_TENPO Then
        xSql = xSql & "   , MENU.店舗CD "
    End If
    xSql = xSql & "       , MENU.新予約日 "
    xSql = xSql & "       , MENU.予約日 "
    xSql = xSql & "       , MENU.ﾒﾆｭｰCD ﾒﾆｭｰCD  "
    xSql = xSql & "     FROM "
    xSql = xSql & "       WTM_ﾚｼﾋﾟ複数明細 LIST WITH(NOLOCK) "
	If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_GYOTAI Then
        xSql = xSql & "       INNER JOIN M_ﾒﾆｭｰ MENU WITH(NOLOCK) "
    Else
        xSql = xSql & "       INNER JOIN M_店舗ﾒﾆｭｰ MENU WITH(NOLOCK) "
    End If
    xSql = xSql & "         ON LIST.企業CD = MENU.企業CD  "
    xSql = xSql & "         AND LIST.コード = MENU.ﾒﾆｭｰCD  "

	If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_TENPO AND _
        Trim(CStr(Request("hidSelTenpoList"))) <> "0" Then
        xSql = xSql & " INNER JOIN MT_店舗選択表示 MT WITH(NOLOCK) "
	    xSql = xSql & " ON MT.ﾛｸﾞｵﾝ企業CD = ? "
        Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
	    xSql = xSql & " AND MT.表示順 IN (" & Trim(CStr(Request("hidSelTenpoList"))) & ")"
	    xSql = xSql & " AND MT.表示店舗CD = MENU.店舗CD "
    End If

    If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_GYOTAI Then
        xSql = xSql & afGetConditionFromScreenSyokzai_MULTI(0, xParameterList)
        xSql = xSql & "   ) A  "
        xSql = xSql & "   INNER JOIN M_ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
        xSql = xSql & "     ON A.企業CD = RECIPEMST.企業CD  "
        xSql = xSql & "     AND A.業態CD = RECIPEMST.業態CD  "
        xSql = xSql & "     AND A.ﾒﾆｭｰCD = RECIPEMST.ﾒﾆｭｰCD  "
    Else
        xSql = xSql & afGetConditionFromScreenSyokzai_MULTI(1, xParameterList)
        xSql = xSql & "   ) A  "
        xSql = xSql & "   INNER JOIN M_店舗ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
        xSql = xSql & "     ON A.企業CD = RECIPEMST.企業CD  "
        xSql = xSql & "     AND A.店舗CD = RECIPEMST.店舗CD  "
        xSql = xSql & "     AND A.ﾒﾆｭｰCD = RECIPEMST.ﾒﾆｭｰCD  "
    End If

    xSql = xSql & " WHERE "
    xSql = xSql & "   RECIPEMST.企業CD = ?  "
    Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
    xSql = xSql & "   AND RECIPEMST.ﾒﾆｭｰ区分 = 0 "

    If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_TENPO Then
        xSql = xSql & " UNION "
        xSql = xSql & " SELECT "
        xSql = xSql & "   A.企業CD "
        xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ区分 ﾚｼﾋﾟ設定単位 "
        xSql = xSql & "   , CASE "
        xSql = xSql & "     WHEN RECIPEMST.ﾚｼﾋﾟ区分=0 OR RECIPEMST.ﾚｼﾋﾟ区分 = 1 THEN RECIPEMST.業態CD  "
	    xSql = xSql & "     ELSE 0 END 業態店舗CD "
        xSql = xSql & "   , RECIPEMST.ﾒﾆｭｰ区分 ﾒﾆｭｰ半製品区分 "
        xSql = xSql & "   , CASE  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 0  "
        xSql = xSql & "     THEN 1  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2  "
        xSql = xSql & "     THEN 2  "
        xSql = xSql & "     ELSE ''  "
        xSql = xSql & "     END 登録ﾓｰﾄﾞ "
        xSql = xSql & "   ,CASE  "
        xSql = xSql & "      WHEN RECIPEMST.新旧区分 = 2 AND A.新予約日 <> '9999/99/99' "
        xSql = xSql & "      THEN A.新予約日 "
        xSql = xSql & "      WHEN A.予約日 <> '0000/00/00' "
        xSql = xSql & "      THEN A.予約日 "
        xSql = xSql & "      ELSE '' END 予約日 "
        xSql = xSql & "   , A.ﾒﾆｭｰCD ﾒﾆｭｰCD "
        xSql = xSql & "   , '[' + RECIPEMST.食材CD + ']' 食材CD "
        xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ登録数使用数量 使用数量 "
        xSql = xSql & "   , RECIPEMST.発注制御区分 発注制御区分 "
        xSql = xSql & "   , 0 原価更新区分 "
        xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ登録数 レシピ登録量  "
        xSql = xSql & " FROM "
        xSql = xSql & "   (  "
        xSql = xSql & "     SELECT "
        xSql = xSql & "       LIST.企業CD 企業CD "
        xSql = xSql & "       , MENU.業態CD "
        xSql = xSql & "       , MENU.店舗CD "
        xSql = xSql & "       , MENU.新予約日 "
        xSql = xSql & "       , MENU.予約日 "
        xSql = xSql & "       , MENU.ﾒﾆｭｰCD ﾒﾆｭｰCD  "
        xSql = xSql & "     FROM "
        xSql = xSql & "       WTM_ﾚｼﾋﾟ複数明細 LIST WITH(NOLOCK) "
        xSql = xSql & "       INNER JOIN M_店舗ﾒﾆｭｰ MENU WITH(NOLOCK) "
        xSql = xSql & "         ON LIST.企業CD = MENU.企業CD  "
        xSql = xSql & "         AND LIST.コード = MENU.ﾒﾆｭｰCD  "
        If  Trim(CStr(Request("hidSelTenpoList"))) <> "0" Then
            xSql = xSql & " INNER JOIN MT_店舗選択表示 MT WITH(NOLOCK) "
	        xSql = xSql & " ON MT.ﾛｸﾞｵﾝ企業CD = ? "
            Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
	        xSql = xSql & " AND MT.表示順 IN (" & Trim(CStr(Request("hidSelTenpoList"))) & ")"
	        xSql = xSql & " AND MT.表示店舗CD = MENU.店舗CD "
        End If
        xSql = xSql & afCommonWhereCondition(xParameterList)
        '店舗レシピがあるものは除外
        xSql = xSql & " AND NOT EXISTS(SELECT * FROM M_店舗ﾚｼﾋﾟ WITH(NOLOCK) WHERE 企業CD= ? AND 店舗CD IN (MENU.店舗CD) AND ﾒﾆｭｰCD IN (MENU.ﾒﾆｭｰCD)) "
        Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
        xSql = xSql & "   ) A  "
        xSql = xSql & "   INNER JOIN M_ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
        xSql = xSql & "     ON A.企業CD = RECIPEMST.企業CD  "
        xSql = xSql & "     AND A.業態CD = RECIPEMST.業態CD  "
        xSql = xSql & "     AND A.ﾒﾆｭｰCD = RECIPEMST.ﾒﾆｭｰCD  "
        xSql = xSql & " WHERE "
        xSql = xSql & "   RECIPEMST.企業CD = ?  "
        Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
        xSql = xSql & "   AND RECIPEMST.ﾒﾆｭｰ区分 = 0 "
        xSql = xSql & "   AND RECIPEMST.ﾚｼﾋﾟ区分 = 1 "
    End If

    xSql = xSql & " ORDER BY ﾚｼﾋﾟ設定単位,業態店舗CD,ﾒﾆｭｰCD,登録ﾓｰﾄﾞ "

	'コマンドオブジェクト取得
On Error Resume Next    'Require For Download. （ダウンロード処理のため必要）

    'SQL発行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xListTbl, "afSelectMeisai_SHORI_MODE_MEISAI_MULTI(recipe_csvDownload.asp)", apstrLogName, False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afSelectMeisai_SHORI_MODE_MEISAI_MULTI = True
    Case SQL_DATA_NONE
        afSelectMeisai_SHORI_MODE_MEISAI_MULTI = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select

    Set xParameterList = Nothing

End Function
%>

<%
Function afSelectMeisai_SHORI_MODE_MEISAI_TANITU()
'************************************************************************
'*  関数名      : afSelectMeisai_SHORI_MODE_MEISAI_TANITU
'*  機能概要    : WTM_ﾚｼﾋﾟ単一明細からCSVダウンロードデータ抽出(ﾒﾆｭｰ)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*	備考		: 本関数に修正が発生した場合、以下にも修正が必要になる場合があります。
'*	              (検索処理)meisai_ajax_search.asp afCreateWkTanitu
'*  更新履歴    : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xParameterList
    Dim objCommand
    Dim xResultCode

    afSelectMeisai_SHORI_MODE_MEISAI_TANITU = false

    xSql = ""
    Set xParameterList = New ParameterList
    
    xSql = xSql & " SELECT "
    xSql = xSql & "   A.企業CD "
    xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ区分 ﾚｼﾋﾟ設定単位 "
    xSql = xSql & "     ,CASE  "
    xSql = xSql & "      WHEN RECIPEMST.ﾚｼﾋﾟ区分=0 OR RECIPEMST.ﾚｼﾋﾟ区分 = 1 THEN A.業態CD "
    xSql = xSql & "      ELSE 0 END 業態店舗CD "
    xSql = xSql & "   , RECIPEMST.ﾒﾆｭｰ区分 ﾒﾆｭｰ半製品区分 "
    xSql = xSql & "   , CASE  "
    xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 0  "
    xSql = xSql & "     THEN 1  "
    xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2  "
    xSql = xSql & "     THEN 2  "
    xSql = xSql & "     ELSE ''  "
    xSql = xSql & "     END 登録ﾓｰﾄﾞ "
    xSql = xSql & "   , CASE "
    xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2  "
    xSql = xSql & "     AND A.新予約日 <> '9999/99/99' " 
    xSql = xSql & "     THEN A.新予約日  "
    xSql = xSql & "     WHEN A.予約日 <> '0000/00/00'  "
    xSql = xSql & "     THEN A.予約日  "
    xSql = xSql & "     ELSE ''  "
    xSql = xSql & "     END 予約日 "
    xSql = xSql & "   , A.ﾒﾆｭｰCD ﾒﾆｭｰCD "
    xSql = xSql & "   , '[' + RECIPEMST.食材CD + ']' 食材CD "
    xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ登録数使用数量 使用数量 "
    xSql = xSql & "   , RECIPEMST.発注制御区分 発注制御区分 "
    xSql = xSql & "   , 0 原価更新区分 "
    xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ登録数 レシピ登録量  "
    xSql = xSql & " FROM "
    xSql = xSql & "   (  "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       LIST.企業CD 企業CD "
    xSql = xSql & "       , LIST.設定単位 "
    xSql = xSql & "       , MENU.業態CD "
    xSql = xSql & "       , MENU.新予約日 "
    xSql = xSql & "       , MENU.予約日 "
    xSql = xSql & "       , MENU.ﾒﾆｭｰCD ﾒﾆｭｰCD  "
    xSql = xSql & "     FROM "
    xSql = xSql & "       WTM_ﾚｼﾋﾟ単一明細 LIST WITH(NOLOCK) "
    xSql = xSql & "   INNER JOIN M_ﾒﾆｭｰ MENU WITH(NOLOCK) "
    xSql = xSql & "   ON LIST.業態CD = MENU.業態CD  "
    xSql = xSql & "         AND LIST.企業CD = MENU.企業CD  "
    xSql = xSql & "         AND LIST.コード = MENU.ﾒﾆｭｰCD  "
    xSql = xSql & afCommonWhereCondition(xParameterList)
    xSql = xSql & "   ) A  "
    xSql = xSql & "   INNER JOIN M_ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
    xSql = xSql & "     ON A.企業CD = RECIPEMST.企業CD  "
    xSql = xSql & "     AND A.業態CD = RECIPEMST.業態CD  "
    xSql = xSql & "     AND A.ﾒﾆｭｰCD = RECIPEMST.ﾒﾆｭｰCD  "
    If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_TENPO Or _
                CLng(Request("hidMenuSiyoFlg")) = P_CON_TENPOMENU Then   
        xSql = xSql & "     AND RECIPEMST.ﾚｼﾋﾟ区分 = 1  "        
    Else
        xSql = xSql & "     AND RECIPEMST.ﾚｼﾋﾟ区分 IN (0, 1)  "
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "   RECIPEMST.企業CD = ?  "
    Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
    xSql = xSql & "   AND RECIPEMST.ﾒﾆｭｰ区分 = 0 "

    'M_店舗ﾚｼﾋﾟ
    If CLng(Request("hidMeisaiTani")) = P_CON_MENUTANI_TENPO Or _
                CLng(Request("hidMenuSiyoFlg")) = P_CON_TENPOMENU Then
        xSql = xSql & " UNION "
        xSql = xSql & " SELECT "
        xSql = xSql & "   A.企業CD "
        xSql = xSql & "   , 2 ﾚｼﾋﾟ設定単位 "
        xSql = xSql & "   , RECIPEMST.店舗CD 業態店舗CD "
        xSql = xSql & "   , RECIPEMST.ﾒﾆｭｰ区分 ﾒﾆｭｰ半製品区分 "
        xSql = xSql & "   , CASE  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 0  "
        xSql = xSql & "     THEN 1  "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2  "
        xSql = xSql & "     THEN 2  "
        xSql = xSql & "     ELSE ''  "
        xSql = xSql & "     END 登録ﾓｰﾄﾞ "
        xSql = xSql & "   , CASE "
        xSql = xSql & "     WHEN RECIPEMST.新旧区分 = 2  "
        xSql = xSql & "     AND A.新予約日 <> '9999/99/99' " 
        xSql = xSql & "     THEN A.新予約日  "
        xSql = xSql & "     WHEN A.予約日 <> '0000/00/00'  "
        xSql = xSql & "     THEN A.予約日  "
        xSql = xSql & "     ELSE ''  "
        xSql = xSql & "     END 予約日 "
        xSql = xSql & "   , A.ﾒﾆｭｰCD ﾒﾆｭｰCD "
        xSql = xSql & "   , '[' + RECIPEMST.食材CD + ']' 食材CD "
        xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ登録数使用数量 使用数量 "
        xSql = xSql & "   , RECIPEMST.発注制御区分 発注制御区分 "
        xSql = xSql & "   , 0 原価更新区分 "
        xSql = xSql & "   , RECIPEMST.ﾚｼﾋﾟ登録数 レシピ登録量  "
        xSql = xSql & " FROM "
        xSql = xSql & "   (  "
        xSql = xSql & "     SELECT "
        xSql = xSql & "       LIST.企業CD 企業CD "
        xSql = xSql & "       , MENU.業態CD "
        xSql = xSql & "       , MENU.店舗CD "
        xSql = xSql & "       , MENU.新予約日 "
        xSql = xSql & "       , MENU.予約日 "
        xSql = xSql & "       , MENU.ﾒﾆｭｰCD ﾒﾆｭｰCD  "
        xSql = xSql & "     FROM "
        xSql = xSql & "       WTM_ﾚｼﾋﾟ単一明細 LIST WITH(NOLOCK) "
        xSql = xSql & "   INNER JOIN M_店舗ﾒﾆｭｰ MENU WITH(NOLOCK) "
        xSql = xSql & "   ON LIST.店舗CD = MENU.店舗CD  "
        xSql = xSql & "         AND LIST.企業CD = MENU.企業CD  "
        xSql = xSql & "         AND LIST.コード = MENU.ﾒﾆｭｰCD  "
        xSql = xSql & afCommonWhereCondition(xParameterList)
        xSql = xSql & "   ) A  "
        xSql = xSql & "   INNER JOIN M_店舗ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
        xSql = xSql & "     ON A.企業CD = RECIPEMST.企業CD  "
        xSql = xSql & "     AND A.店舗CD = RECIPEMST.店舗CD  "
        xSql = xSql & "     AND A.ﾒﾆｭｰCD = RECIPEMST.ﾒﾆｭｰCD  "
        xSql = xSql & " WHERE "
        xSql = xSql & "   RECIPEMST.企業CD = ?  "
        Call xParameterList.AddNumeric(Trim(CStr(Request("hidKigyoCd"))),8,0)	'企業CD
        xSql = xSql & "   AND RECIPEMST.ﾒﾆｭｰ区分 = 0 "
    End If

    xSql = xSql & " ORDER BY ﾚｼﾋﾟ設定単位,業態店舗CD,ﾒﾆｭｰCD,登録ﾓｰﾄﾞ "

	'コマンドオブジェクト取得
On Error Resume Next    'Require For Download. （ダウンロード処理のため必要）

    'SQL発行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xListTbl, "afSelectMeisai_SHORI_MODE_MEISAI_TANITU(recipe_csvDownload.asp)", apstrLogName, False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afSelectMeisai_SHORI_MODE_MEISAI_TANITU = True
    Case SQL_DATA_NONE
        afSelectMeisai_SHORI_MODE_MEISAI_TANITU = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select

    Set xParameterList = Nothing

End Function
%>


<%
Function afSelectMeisai_SHORI_MODE_MEISAI_GYOTAITENPO()
'************************************************************************
'*  関数名      : afSelectMeisai_SHORI_MODE_MEISAI_GYOTAITENPO
'*  機能概要    : WTM_ﾚｼﾋﾟ業態店舗明細からCSVダウンロードデータ抽出
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*	備考		: 本関数に修正が発生した場合、以下にも修正が必要になる場合があります。
'*	              (検索処理)meisai_ajax_search.asp afCreateWkGyotaiTenpo
'*  更新履歴    : Rev 17.5.25 新規作成 by ishikawa
'************************************************************************
    Dim xIdx
    Dim xSql
    Dim xResultCode
    Dim xParameterList
    Set xParameterList = New ParameterList
    afSelectMeisai_SHORI_MODE_MEISAI_GYOTAITENPO= false
    xSql = ""

    '--業態抽出--
    xSql = xSql & " SELECT  "
    xSql = xSql & "     LIST.企業CD 企業CD "
    xSql = xSql & "     ,RECIPEMST.ﾚｼﾋﾟ区分 ﾚｼﾋﾟ設定単位 "
    xSql = xSql & "     ,CASE  "
    xSql = xSql & "      WHEN RECIPEMST.ﾚｼﾋﾟ区分=0 OR RECIPEMST.ﾚｼﾋﾟ区分 = 1 THEN LIST.業態CD "
    xSql = xSql & "      WHEN RECIPEMST.ﾚｼﾋﾟ区分=2 THEN LIST.店舗CD "
    xSql = xSql & "      ELSE 0 END 業態店舗CD "
    xSql = xSql & "     ,RECIPEMST.ﾒﾆｭｰ区分 ﾒﾆｭｰ半製品区分 "
    xSql = xSql & "     ,CASE  "
    xSql = xSql & "      WHEN RECIPEMST.新旧区分=0 THEN 1 "
    xSql = xSql & "      WHEN RECIPEMST.新旧区分=2 THEN 2 "
    xSql = xSql & "      ELSE '' END 登録ﾓｰﾄﾞ "
    xSql = xSql & "     ,CASE  "
    xSql = xSql & "      WHEN RECIPEMST.新旧区分 = 2 AND MENU.新予約日 <> '9999/99/99' "
    xSql = xSql & "      THEN MENU.新予約日 "
    xSql = xSql & "      WHEN MENU.予約日 <> '0000/00/00' "
    xSql = xSql & "      THEN MENU.予約日 "
    xSql = xSql & "      ELSE '' END 予約日 "
    xSql = xSql & "     ,MENU.ﾒﾆｭｰCD ﾒﾆｭｰCD "
    xSql = xSql & "     ,'[' + RECIPEMST.食材CD + ']' 食材CD "
    xSql = xSql & "     ,RECIPEMST.ﾚｼﾋﾟ登録数使用数量 使用数量 "
    xSql = xSql & "     ,RECIPEMST.発注制御区分 発注制御区分 "
    xSql = xSql & "     ,0 原価更新区分 "
    xSql = xSql & "     ,RECIPEMST.ﾚｼﾋﾟ登録数 レシピ登録量 "
    xSql = xSql & " FROM WTM_ﾚｼﾋﾟ業態店舗明細 LIST WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ MENU WITH(NOLOCK) "
    xSql = xSql & " ON LIST.企業CD=MENU.企業CD "
    xSql = xSql & " AND LIST.業態CD=MENU.業態CD "
    xSql = xSql & " INNER JOIN M_ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
    xSql = xSql & " ON MENU.企業CD=RECIPEMST.企業CD "
    xSql = xSql & " AND MENU.業態CD=RECIPEMST.業態CD "
    xSql = xSql & " AND MENU.ﾒﾆｭｰCD=RECIPEMST.ﾒﾆｭｰCD "
    '----絞込条件---
    xSql = xSql & afGetConditionFromScreen(0)
    xSql = xSql & afGetConditionFromScreenSyokzai_GYOTAITENPO(0, xParameterList)
    xSql = xSql & afCommonWhereCondition(xParameterList)
    xSql = xSql & " AND RECIPEMST.ﾚｼﾋﾟ区分 IN(0,1)  "

    xSql = xSql & " UNION "

    '--店舗抽出--
    xSql = xSql & " SELECT  "
    xSql = xSql & "     LIST.企業CD 企業CD "
    xSql = xSql & "     ,2 ﾚｼﾋﾟ設定単位 "
    xSql = xSql & "     ,LIST.店舗CD 業態店舗CD "
    xSql = xSql & "     ,RECIPEMST.ﾒﾆｭｰ区分 ﾒﾆｭｰ半製品区分 "
    xSql = xSql & "     ,CASE  "
    xSql = xSql & "     WHEN RECIPEMST.新旧区分=0 THEN 1 "
    xSql = xSql & "     WHEN RECIPEMST.新旧区分=2 THEN 2 "
    xSql = xSql & "     ELSE '' END 登録ﾓｰﾄﾞ "
    xSql = xSql & "     ,CASE  "
    xSql = xSql & "      WHEN RECIPEMST.新旧区分 = 2 AND MENU.新予約日 <> '9999/99/99' "
    xSql = xSql & "      THEN MENU.新予約日 "
    xSql = xSql & "      WHEN MENU.予約日 <> '0000/00/00' "
    xSql = xSql & "      THEN MENU.予約日 "
    xSql = xSql & "      ELSE '' END 予約日 "
    xSql = xSql & "     ,MENU.ﾒﾆｭｰCD ﾒﾆｭｰCD "
    xSql = xSql & "     ,'[' + RECIPEMST.食材CD + ']' 食材CD "
    xSql = xSql & "     ,RECIPEMST.ﾚｼﾋﾟ登録数使用数量 使用数量 "
    xSql = xSql & "     ,RECIPEMST.発注制御区分 発注制御区分 "
    xSql = xSql & "     ,0 原価更新区分 "
    xSql = xSql & "     ,RECIPEMST.ﾚｼﾋﾟ登録数 レシピ登録量 "
    xSql = xSql & " FROM WTM_ﾚｼﾋﾟ業態店舗明細 LIST WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN M_店舗ﾒﾆｭｰ MENU WITH(NOLOCK) "
    xSql = xSql & " ON LIST.企業CD=MENU.企業CD "
    xSql = xSql & " AND LIST.店舗CD=MENU.店舗CD "
    xSql = xSql & " INNER JOIN M_店舗ﾚｼﾋﾟ RECIPEMST WITH(NOLOCK) "
    xSql = xSql & " ON RECIPEMST.企業CD=MENU.企業CD "
    xSql = xSql & " AND RECIPEMST.店舗CD=MENU.店舗CD "
    xSql = xSql & " AND RECIPEMST.ﾒﾆｭｰCD=MENU.ﾒﾆｭｰCD "
    '----絞込条件---
    xSql = xSql & afGetConditionFromScreen(1)
    xSql = xSql & afGetConditionFromScreenSyokzai_GYOTAITENPO(1, xParameterList)
    xSql = xSql & afCommonWhereCondition(xParameterList)
    xSql = xSql & " AND RECIPEMST.食材CD<>'' "

    xSql = xSql & " ORDER BY ﾚｼﾋﾟ設定単位,業態店舗CD,ﾒﾆｭｰCD,登録ﾓｰﾄﾞ "

	'コマンドオブジェクト取得
On Error Resume Next    'Require For Download. （ダウンロード処理のため必要）
    'SQL発行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xListTbl, "afSelectMeisai_SHORI_MODE_MEISAI_GYOTAITENPO(recipe_csvDownload.asp)", apstrLogName, False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afSelectMeisai_SHORI_MODE_MEISAI_GYOTAITENPO = True
    Case SQL_DATA_NONE
        afSelectMeisai_SHORI_MODE_MEISAI_GYOTAITENPO = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = 99
        End If
    End Select
	Set xParameterList = Nothing
End Function
%>


