<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tgf440/const.asp"-->
<!--#INCLUDE FILE="../tgf440/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*              : Rev 14.7.9  不要Include削除対応 by 鈴木
'*				: Rev 15.3.30 WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄのデータ作成(一覧⇒入力への遷移に使用するﾒﾆｭｰ内の食材CD）を追加 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	'■変数宣言
	Dim apintRcdCount			'検索結果全レコード数	
	Dim apintPageHoukou			'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	Dim apintMaxCount			'1ページ最大表示件数
	Dim aplngRcdNumber			'レコード位置
	Dim apintResult				'SQLの結果を返す
	Dim objBASP
	Dim apListTbl()				'結果が格納される配列
	Dim apHaikiGoukeiListTbl()	'廃棄合計金額が格納される配列
	Dim apintHaikibiShitei		'廃棄日0:単日指定、1:範囲指定
	Dim apintTempo				'選択された店舗セレクトボックス
	Dim apintBumon				'選択された部門CD
	Dim apintBumonName			'選択された部門名
	Dim apstrstrHaikibiFrom		'廃棄日From
	Dim apstrstrHaikibiTo		'廃棄日To
	Dim apstrShokuzaiCdFrom		'食材コードFrom
	Dim	apstrShokuzaiCdTo		'食材コードTo
	Dim	apintShokuzaiCdKbn		'食材コード区分
	Dim apstrShokuzaiNm			'食材名称
	Dim	apstrMenuCdFrom			'メニューコードFrom
	Dim	apstrMenuCdTo			'メニューコードTo
	Dim	apintMenuCdKbn			'メニューコード区分
	Dim apstrMenuNm				'メニュー名称
	Dim apWkSystemTime			'ワークテーブル作成日時
	Dim apintFlug				'0:検索実行、1:ページ遷移
	
	Dim apintShokuzaiShiteiFlg  '食材の絞り込みが指定されているかどうかのﾌﾗｸﾞ

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

	'POSTされた値を取得

	Set objBASP 		= Server.CreateObject("BASP21")
	apstrLogName     	= cfRequestToCStr("strLogName")
	apintPageHoukou     = cfRequestToCLng("intPageHoukou", 0)										'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	apintMaxCount 		= cfRequestToCLng("intPageKensu",0)											'1ページ最大表示件数
	aplngRcdNumber		= cfRequestToCLng("lngRcdNumber", 0)										'レコード位置
	apintHaikibiShitei	= cfRequestToCLng("intHaikibiShitei", 0)									'0:単日指定、1:範囲指定
	apintTempo			= cfRequestToClng("intTempo", 0)											'店舗Index
	apintBumon			= cfRequestToClng("intBumon", 0)											'部門
	apintBumonName		= cfRequestToCStrWithBASP("intBumontext", objBASP)							'部門名
	apstrstrHaikibiFrom	= cfRequestToCStr("strHaikibiFrom")											'廃棄日From
	apstrstrHaikibiTo	= cfRequestToCStr("strHaikibiTo")											'廃棄日To
	apstrShokuzaiCdFrom	= cfRequestToCStr("strShokuzaiCdFrom")										'食材コードFrom
	apstrShokuzaiCdTo	= cfRequestToCStr("strShokuzaiCdTo")										'食材コードTo
	apintShokuzaiCdKbn	= cfRequestToCLng("intShokuzaiCdKbn", P_CON_MEISAI_SYOKUZAI_VALUE)			'食材コード区分
	apstrShokuzaiNm		= cfRequestToCStrWithBASP("strShokuzaiNm", objBASP)							'食材名称
	apstrMenuCdFrom		= cfRequestToCStr("strMenuCdFrom")											'メニューコードFrom
	apstrMenuCdTo		= cfRequestToCStr("strMenuCdTo")											'メニューコードTo
	apintMenuCdKbn		= cfRequestToCLng("intMenuCdKbn", P_CON_MEISAI_MENU_VALUE)					'メニューコード区分
	apstrMenuNm			= cfRequestToCStrWithBASP("strMenuNm", objBASP)								'メニュー名称
	apintFlug 			= cfRequestToCLng("intFlug",0)												'0:検索実行、1:ページ遷移
	apWkSystemTime 		= cfIIf(cfRequestToCStr("strWkSystemTime")<>"",cfRequestToCStr("strWkSystemTime"),cfSetDatetime())	'ワークテーブル作成日時
	apintFcMode     	= cfRequestToCLng("intFcMode", 0)
	apstrKitenDay     	= cfRequestToCStr("strKitenDay")
	apintShokuzaiShiteiFlg = cfRequestToCLng("ShokuzaiShiteiFlg",0)
	Set objBASP = Nothing
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Select Case apintFlug
	case 0	'◆検索実行
		 Call csCollectOperationLog("検索実行")
		If apstrwkComType = 3 Then		'本部ログイン
			'Indexから店舗CDの取得
			apintTempo = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintTempo, apblnConst_DebugMode)
		End If	
	
		If Not(afInsert_WTG_HaikiIchiran()) Then   			 	'WTG_廃棄一覧  データ作成
	   		Call asSetErrResult()
		End If
		
		If Not(afInsert_WTG_HaikiIchiranMenuList()) Then   		'WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄ  データ作成
	   		Call asSetErrResult()
		End If
	
		If Not(afHaiki_Goukei()) Then  	'廃棄合計金額計算
	    	Call asSetErrResult()	
		End If
	End Select

	If Not(afMeisai_Hyouji()) Then     	'◆明細表示データ作成
	    Call asSetErrResult()	
	End If
		
	Response.Clear()
	Call asCreateHtml_Meisai_Search()	'◆明細表示HTML
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase


Sub asSetErrResult()
'************************************************************************
'*  関数名　　: asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.10.8 新規作成 by 安田
'*            : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

	Select Case apintResult
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE 'タイムアウト
		Response.Clear()
		Response.Write("timeout")
		Response.End
	Case G_CON_RESULT_CODE_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
	Case G_CON_RESULT_CODE_NO_DATA  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Response.End
	End Select

End Sub

function afInsert_WTG_HaikiIchiran()
'************************************************************************
'*  関数名      : function afInsert_WTG_HaikiIchiran()
'*  機能概要    : ワークテーブルに登録
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************	

    afInsert_WTG_HaikiIchiran = false

    Dim xParameterList
    Dim xListCnt
    Dim xSql
    Dim xResultCode
    Dim xIdx
    Dim xPara
    Dim xarrTemp
    Dim xMenuSearchFlag
    xMenuSearchFlag = False
    
    Set xParameterList = New ParameterList

    'ワーク削除
    xSql = ""
    xSql = xSql & " DELETE FROM WTG_廃棄一覧"
    xSql = xSql & " WHERE SESSIONID = ?"
    Call xParameterList.AddVarchar(Session.sessionid, 20)
    xSql = xSql & " AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apWkSystemTime, 19)
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xListCnt, "afInsert_WTG_HaikiIchiran(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

    xParameterList.Clear()
    'ワーク登録
    xSql = ""
    xSql = xSql & "insert into WTG_廃棄一覧"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 廃棄日"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 店舗名称"
    xSql = xSql & "     , 部門CD"
    xSql = xSql & "     , 部門名称"
    xSql = xSql & "     , メニュー区分"
    xSql = xSql & "     , メニュー廃棄金額"
    xSql = xSql & "     , 半製品廃棄金額"
    xSql = xSql & "     , 食材廃棄金額) "

	'★メニュー廃棄を取得する場合
    xSql = xSql & "SELECT ? "
    Call xParameterList.AddVarchar(Session.sessionid, 20)
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(apWkSystemTime, 19)
    xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    xSql = xSql & "     , G_食材廃棄F.廃棄日 "
    xSql = xSql & "     , G_食材廃棄F.店舗CD "
    xSql = xSql & "     , M_店舗.店舗名称 "
    xSql = xSql & "     , G_食材廃棄F.部門CD "
    xSql = xSql & "     , M_部門.部門名称 "
    xSql = xSql & "     , G_食材廃棄F.メニュー区分 "
    xSql = xSql & "     , SUM(G_食材廃棄F.廃棄金額) as メニュー金額 "
    xSql = xSql & "     , null as 半製品金額 "
    xSql = xSql & "     , null as 食材金額 "
    xSql = xSql & "  FROM G_食材廃棄F "
    xSql = xSql & "  LEFT JOIN M_店舗 "
    xSql = xSql & "    ON G_食材廃棄F.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "   AND G_食材廃棄F.企業CD = M_店舗.企業CD "
    xSql = xSql & "  LEFT JOIN M_部門 "
    xSql = xSql & "    ON G_食材廃棄F.部門CD = M_部門.部門CD "
    xSql = xSql & "   AND G_食材廃棄F.店舗CD = M_部門.店舗CD "
    xSql = xSql & "   AND G_食材廃棄F.企業CD = M_部門.企業CD "
    xSql = xSql & "  LEFT JOIN M_企業食材 "
    xSql = xSql & "    ON G_食材廃棄F.企業CD = M_企業食材.企業CD "
    xSql = xSql & "   AND G_食材廃棄F.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN M_ﾒﾆｭｰ"
    xSql = xSql & "    ON M_ﾒﾆｭｰ.企業CD = G_食材廃棄F.企業CD"
    xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD = M_店舗.業態CD"
    xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = G_食材廃棄F.ﾒﾆｭｰCD"
    xSql = xSql & "  LEFT JOIN M_店舗ﾒﾆｭｰ"
    xSql = xSql & "    ON M_店舗ﾒﾆｭｰ.企業CD = G_食材廃棄F.企業CD"
    xSql = xSql & "   AND M_店舗ﾒﾆｭｰ.店舗CD = G_食材廃棄F.店舗CD"
    xSql = xSql & "   AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = G_食材廃棄F.ﾒﾆｭｰCD"
    xSql = xSql & " WHERE G_食材廃棄F.企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    '店舗条件
    If apstrwkComType = 4 Then
        '◆店舗起動時
        xSql = xSql & "   AND G_食材廃棄F.店舗CD = ? "  	'ログイン店舗CD
        Call xParameterList.AddNumeric(aplngLogonTempoCd, 4, 0)
    Else
        '◆本部起動時
        If apintTempo <> 0 Then
            '店舗が「選択なし以外」の場合
            xSql = xSql & "   AND G_食材廃棄F.店舗CD = ? "
            Call xParameterList.AddNumeric(apintTempo, 4, 0)
        ElseIf apintTempo = 0 AND apintBumon <> 0 Then
            '店舗が「選択なし」AND 部門が「選択なし以外」
            xSql = xSql & "   AND M_部門.部門名称 = ? "
            Call xParameterList.AddVarchar(apintBumonName, 30)
        End If
    End If
    '部門条件
    If apintBumon <> 0 Then 
        '部門が「選択なし以外」の場合
        xSql = xSql & "   AND G_食材廃棄F.部門CD = ? "
        Call xParameterList.AddNumeric(apintBumon, 4, 0)
    End If
    '日付条件
    If apintHaikibiShitei = 0 Then
        '単日指定
        xSql = xSql & "   AND G_食材廃棄F.廃棄日 = ? "
        Call xParameterList.AddVarchar(apstrstrHaikibiFrom, 19)
    Else
        '範囲指定
        xSql = xSql & "   AND G_食材廃棄F.廃棄日 >= ? "
        Call xParameterList.AddVarchar(apstrstrHaikibiFrom, 19)
        xSql = xSql & "   AND G_食材廃棄F.廃棄日 <=  ? "
        Call xParameterList.AddVarchar(apstrstrHaikibiTo, 19)
    End If
    xSql = xSql & "   AND G_食材廃棄F.メニュー区分 = 0 "
    xSql = xSql & "   AND G_食材廃棄F.廃棄区分 	= 0 "
    xSql = xSql & "   AND G_食材廃棄F.廃棄数量 	<> 0 "
    'メニューコード入力時
    Select Case apintMenuCdKbn
        Case P_CON_MEISAI_MENU_VALUE
            '値指定
            If apstrMenuCdFrom <> "" Then
                xSql = xSql & "AND G_食材廃棄F.ﾒﾆｭｰCD = ? "
                Call  xParameterList.AddVarchar(apstrMenuCdFrom, 20)
                xMenuSearchFlag = True
            End If
        Case P_CON_MEISAI_MENU_VALUES
            '複数指定
            If apstrMenuCdFrom <> "" Then
                xarrTemp = Split(apstrMenuCdFrom, ",")
                xSql = xSql & "AND G_食材廃棄F.ﾒﾆｭｰCD IN ("
                For xIdx = 0 To UBound(xarrTemp)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call  xParameterList.AddVarchar(Trim(xarrTemp(xIdx)), 20)	
                Next
                xSql = xSql & ")"
                xMenuSearchFlag = True
            End If
        Case P_CON_MEISAI_MENU_FRONTMATCH
            '前方一致指定
            If apstrMenuCdFrom <> "" Then
                xSql = xSql & "AND G_食材廃棄F.ﾒﾆｭｰCD LIKE ? "
                Call  xParameterList.AddVarchar(apstrMenuCdFrom & "%", 21)
                xMenuSearchFlag = True
            End If
        Case P_CON_MEISAI_MENU_FANGE
            '範囲指定
            If apstrMenuCdFrom <> "" Then
                xSql = xSql & "AND G_食材廃棄F.ﾒﾆｭｰCD >= ? "
                Call  xParameterList.AddVarchar(apstrMenuCdFrom, 20)
                xMenuSearchFlag = True
            End If
            If apstrMenuCdTo <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & " G_食材廃棄F.ﾒﾆｭｰCD <= ? "
                Call  xParameterList.AddVarchar(apstrMenuCdTo, 20)
                xMenuSearchFlag = True
            End If
    End Select
    'メニュー名称入力時
    If apstrMenuNm <> "" Then
        xSql = xSql & "   AND (M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE ? OR M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE ? )"
        Call  xParameterList.AddVarchar("%" & apstrMenuNm & "%", 52)
        Call  xParameterList.AddVarchar("%" & apstrMenuNm & "%", 52)
        xMenuSearchFlag = True
    End If
    '食材絞込条件に入力が存在する場合
    If (apstrShokuzaiNm <> "") Or (apstrShokuzaiCdFrom <> "") Or (apintShokuzaiCdKbn = P_CON_MEISAI_SYOKUZAI_FANGE And apstrShokuzaiCdTo <> "") Then
    	apintShokuzaiShiteiFlg = 1
        xSql = xSql & "   AND EXISTS "
        xSql = xSql & "        (SELECT *"
        xSql = xSql & "           FROM G_食材廃棄F TMP_抽出"
        xSql = xSql & "           LEFT JOIN M_企業食材 "
        xSql = xSql & "             ON M_企業食材.企業CD = TMP_抽出.企業CD "
        xSql = xSql & "            AND M_企業食材.企業食材CD = TMP_抽出.企業食材CD "
        xSql = xSql & "          WHERE TMP_抽出.企業CD   = G_食材廃棄F.企業CD"
        xSql = xSql & "            AND TMP_抽出.店舗CD   = G_食材廃棄F.店舗CD"
        xSql = xSql & "            AND TMP_抽出.部門CD   = G_食材廃棄F.部門CD"
        xSql = xSql & "            AND TMP_抽出.廃棄日   = G_食材廃棄F.廃棄日"
        xSql = xSql & "            AND TMP_抽出.廃棄区分 = G_食材廃棄F.廃棄区分"
        xSql = xSql & "            AND TMP_抽出.ﾒﾆｭｰ区分 = G_食材廃棄F.ﾒﾆｭｰ区分"
        xSql = xSql & "            AND TMP_抽出.ﾒﾆｭｰCD   = G_食材廃棄F.ﾒﾆｭｰCD"
        Select Case apintShokuzaiCdKbn
            Case P_CON_MEISAI_SYOKUZAI_VALUE
                '値指定
                If apstrShokuzaiCdFrom <> "" Then
                    xSql = xSql & "            AND TMP_抽出.企業食材CD = ? "
                    Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom, 13)
                End If
            Case P_CON_MEISAI_SYOKUZAI_VALUES
                '複数指定
                If apstrShokuzaiCdFrom <> "" Then
                    xarrTemp = Split(apstrShokuzaiCdFrom, ",")
                    xSql = xSql & "            AND TMP_抽出.企業食材CD IN ("
                    For xIdx = 0 To UBound(xarrTemp)
                        If xIdx = 0 Then
                        xSql = xSql & "?"
                        Else
                        xSql = xSql & ", ?"
                        End If
                        Call  xParameterList.AddVarchar(Trim(xarrTemp(xIdx)), 13)	
                    Next
                    xSql = xSql & ")"
                End If
            Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
                '前方一致指定
                If apstrShokuzaiCdFrom <> "" Then
                xSql = xSql & "            AND TMP_抽出.企業食材CD LIKE ? "
                Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom & "%", 14)
                End If
            Case P_CON_MEISAI_SYOKUZAI_FANGE
                '範囲指定
                If apstrShokuzaiCdFrom <> "" Then
                    xSql = xSql & "            AND TMP_抽出.企業食材CD >= ? "
                    Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom, 13)
                End If
                If apstrShokuzaiCdTo <> "" Then
                xSql = xSql & "            AND TMP_抽出.企業食材CD <= ? "
                Call  xParameterList.AddVarchar(apstrShokuzaiCdTo, 13)
                End If
        End Select
        '食材名称入力時
        If apstrShokuzaiNm <> "" Then
            xSql = xSql & "            AND (M_企業食材.企業食材名称 LIKE ? OR M_企業食材.企業食材ｶﾅ名称 LIKE ?)"
            Call  xParameterList.AddVarchar("%" & apstrShokuzaiNm & "%", 52)
            Call  xParameterList.AddVarchar("%" & apstrShokuzaiNm & "%", 52)
        End If
        xSql = xSql & "        )"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & "       G_食材廃棄F.廃棄日"
    xSql = xSql & "     , G_食材廃棄F.店舗CD"
    xSql = xSql & "     , M_店舗.店舗名称"
    xSql = xSql & "     , G_食材廃棄F.部門CD"
    xSql = xSql & "     , M_部門.部門名称"
    xSql = xSql & "     , G_食材廃棄F.メニュー区分 "

    '★半製品廃棄を取得する場合（メニュー絞込条件が存在する場合は取得しない）
    If xMenuSearchFlag = False Then
        xSql = xSql & " UNION "
        xSql = xSql & "SELECT ? "
        Call xParameterList.AddVarchar(Session.sessionid, 20)
        xSql = xSql & "     , ? "
        Call xParameterList.AddVarchar(apWkSystemTime, 19)
        xSql = xSql & "     , ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
        xSql = xSql & "     , G_食材廃棄F.廃棄日 "
        xSql = xSql & "     , G_食材廃棄F.店舗CD "
        xSql = xSql & "     , M_店舗.店舗名称 "
        xSql = xSql & "     , G_食材廃棄F.部門CD "
        xSql = xSql & "     , M_部門.部門名称 "
        xSql = xSql & "     , G_食材廃棄F.メニュー区分 "
        xSql = xSql & "     , null as メニュー金額 "
        xSql = xSql & "     , SUM(G_食材廃棄F.廃棄金額) as 半製品金額 "
        xSql = xSql & "     , null as 食材金額 "
        xSql = xSql & "  FROM G_食材廃棄F "
        xSql = xSql & "  LEFT JOIN M_店舗 "
        xSql = xSql & "    ON G_食材廃棄F.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "   AND G_食材廃棄F.企業CD = M_店舗.企業CD "
        xSql = xSql & "  LEFT JOIN M_部門 "
        xSql = xSql & "    ON G_食材廃棄F.部門CD = M_部門.部門CD "
        xSql = xSql & "   AND G_食材廃棄F.店舗CD = M_部門.店舗CD "
        xSql = xSql & "   AND G_食材廃棄F.企業CD = M_部門.企業CD "
        xSql = xSql & "  LEFT JOIN M_企業食材 "
        xSql = xSql & "    ON G_食材廃棄F.企業CD = M_企業食材.企業CD "
        xSql = xSql & "   AND G_食材廃棄F.企業食材CD = M_企業食材.企業食材CD "
        xSql = xSql & " WHERE G_食材廃棄F.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

        '店舗条件
        If apstrwkComType = 4 Then							'◆店舗起動時
        	xSql = xSql & "AND G_食材廃棄F.店舗CD = ? "  	'ログイン店舗CD
        	Call xParameterList.AddNumeric(aplngLogonTempoCd, 4, 0)
        Else	'◆本部起動時
        	If apintTempo <> 0 Then							'店舗が「選択なし以外」の場合
        		xSql = xSql & "AND G_食材廃棄F.店舗CD = ? " 
        		Call xParameterList.AddNumeric(apintTempo, 4, 0)
        	ElseIf apintTempo = 0 AND apintBumon <> 0 Then	'店舗が「選択なし」AND 部門が「選択なし以外」
        		xSql = xSql & "AND M_部門.部門名称 = ? "
        	 	Call xParameterList.AddVarchar(apintBumonName, 30)
        	End If
        End If
        
        '部門条件
        If apintBumon <> 0 Then 							'部門が「選択なし以外」の場合
        	xSql = xSql & "AND G_食材廃棄F.部門CD = ? "
        	 Call xParameterList.AddNumeric(apintBumon, 4, 0)
        End If
        
        If apintHaikibiShitei = 0 Then	'単日指定
        	xSql = xSql & "AND G_食材廃棄F.廃棄日 = ? "
        	Call xParameterList.AddVarchar(apstrstrHaikibiFrom, 19)
        Else							'範囲指定
        	xSql = xSql & "AND G_食材廃棄F.廃棄日 >= ? "
        	Call xParameterList.AddVarchar(apstrstrHaikibiFrom, 19)
        	xSql = xSql & "AND G_食材廃棄F.廃棄日 <=  ? "
        	Call xParameterList.AddVarchar(apstrstrHaikibiTo, 19)
        End If
        
        xSql = xSql & "AND G_食材廃棄F.メニュー区分 = 1 "
        xSql = xSql & "AND G_食材廃棄F.廃棄区分 	= 0 "
        xSql = xSql & "AND G_食材廃棄F.廃棄数量 	<> 0 "
        
        '食材コード入力時
        Select Case apintShokuzaiCdKbn
        Case P_CON_MEISAI_SYOKUZAI_VALUE
        	'値指定
        	If apstrShokuzaiCdFrom <> "" Then
        		xSql = xSql & "AND G_食材廃棄F.企業食材CD = ? "
        		Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom, 13)
        	End If
        Case P_CON_MEISAI_SYOKUZAI_VALUES
        	'複数指定
        	If apstrShokuzaiCdFrom <> "" Then
        		xarrTemp = Split(apstrShokuzaiCdFrom, ",")
        		xSql = xSql & "AND G_食材廃棄F.企業食材CD IN ("
        		For xIdx = 0 To UBound(xarrTemp)
        			If xIdx = 0 Then
        				xSql = xSql & "?"
        			Else
        				xSql = xSql & ", ?"
        			End If
        			Call  xParameterList.AddVarchar(Trim(xarrTemp(xIdx)), 13)	
        		Next
        		xSql = xSql & ")"
        	End If
        Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
        	'前方一致指定
        	If apstrShokuzaiCdFrom <> "" Then
        		xSql = xSql & "AND G_食材廃棄F.企業食材CD LIKE ? "
        		Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom & "%", 14)
        	End If
        Case P_CON_MEISAI_SYOKUZAI_FANGE
        	'範囲指定
        	If apstrShokuzaiCdFrom <> "" Then
        		xSql = xSql & "AND G_食材廃棄F.企業食材CD >= ? "
        		Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom, 13)
        	End If
        	
        	If apstrShokuzaiCdTo <> "" Then
        		xSql = xSql & "AND G_食材廃棄F.企業食材CD <= ? "
        		Call  xParameterList.AddVarchar(apstrShokuzaiCdTo, 13)
        	End If
        End Select
        
        '食材名称入力時
        If apstrShokuzaiNm <> "" Then
        	xSql = xSql & "AND M_企業食材.企業食材名称 LIKE ? "
        	Call  xParameterList.AddVarchar("%" & apstrShokuzaiNm & "%", 52)
        End If
        xSql = xSql & "GROUP BY  G_食材廃棄F.廃棄日 "
        xSql = xSql & "			,G_食材廃棄F.店舗CD "
        xSql = xSql & "			,M_店舗.店舗名称 "
        xSql = xSql & "			,G_食材廃棄F.部門CD "
        xSql = xSql & "			,M_部門.部門名称 "
        xSql = xSql & "			,G_食材廃棄F.メニュー区分  "
    End If
    
    '★食材廃棄を取得する場合（メニュー絞込条件が存在する場合は取得しない）
    If xMenuSearchFlag = False Then
        xSql = xSql & " UNION "
        xSql = xSql & "SELECT	? "
        Call xParameterList.AddVarchar(Session.sessionid, 20)
        xSql = xSql & "			,? "
        Call xParameterList.AddVarchar(apWkSystemTime, 19)
        xSql = xSql & "    		,? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
        xSql = xSql & "     	,G_食材廃棄F.廃棄日 "
        xSql = xSql & "			,G_食材廃棄F.店舗CD "
        xSql = xSql & "			,M_店舗.店舗名称 "
        xSql = xSql & "			,G_食材廃棄F.部門CD "
        xSql = xSql & "			,M_部門.部門名称 "
        xSql = xSql & " 		,G_食材廃棄F.メニュー区分 "
        xSql = xSql & " 		,null as メニュー金額 "
        xSql = xSql & "			,null as 半製品金額 "
        xSql = xSql & " 		,SUM(G_食材廃棄F.廃棄金額) as 食材金額 "
        xSql = xSql & "FROM G_食材廃棄F "
        xSql = xSql & "LEFT JOIN M_店舗 "
        xSql = xSql & "		  ON G_食材廃棄F.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "		 AND G_食材廃棄F.企業CD = M_店舗.企業CD "
        xSql = xSql & "LEFT JOIN M_部門 "
        xSql = xSql & "		  ON G_食材廃棄F.部門CD = M_部門.部門CD "
        xSql = xSql & "		 AND G_食材廃棄F.店舗CD = M_部門.店舗CD "
        xSql = xSql & "		 AND G_食材廃棄F.企業CD = M_部門.企業CD "
        xSql = xSql & "LEFT JOIN M_企業食材 "
        xSql = xSql & "		  ON G_食材廃棄F.企業CD = M_企業食材.企業CD "
        xSql = xSql & "		 AND G_食材廃棄F.企業食材CD = M_企業食材.企業食材CD "
        xSql = xSql & "WHERE G_食材廃棄F.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

        '店舗条件
        If apstrwkComType = 4 Then
            '◆店舗起動時
            xSql = xSql & "AND G_食材廃棄F.店舗CD = ? "  	'ログイン店舗CD
            Call xParameterList.AddNumeric(aplngLogonTempoCd, 4, 0)
        Else
            '◆本部起動時
            If apintTempo <> 0 Then
                '店舗が「選択なし以外」の場合
                xSql = xSql & "AND G_食材廃棄F.店舗CD = ? " 
                Call xParameterList.AddNumeric(apintTempo, 4, 0)
            ElseIf apintTempo = 0 AND apintBumon <> 0 Then
                '店舗が「選択なし」AND 部門が「選択なし以外」
                xSql = xSql & "AND M_部門.部門名称 = ? "
                Call xParameterList.AddVarchar(apintBumonName, 30)
            End If
        End If
        
        '部門条件
        If apintBumon <> 0 Then 
            '部門が「選択なし以外」の場合
            xSql = xSql & "AND G_食材廃棄F.部門CD = ? "
            Call xParameterList.AddNumeric(apintBumon, 4, 0)
        End If
        
        If apintHaikibiShitei = 0 Then
            '単日指定
            xSql = xSql & "AND G_食材廃棄F.廃棄日 = ? "
            Call xParameterList.AddVarchar(apstrstrHaikibiFrom, 19)
        Else
            '範囲指定
            xSql = xSql & "AND G_食材廃棄F.廃棄日 >= ? "
            Call xParameterList.AddVarchar(apstrstrHaikibiFrom, 19)
            xSql = xSql & "AND G_食材廃棄F.廃棄日 <=  ? "
            Call xParameterList.AddVarchar(apstrstrHaikibiTo, 19)
        End If

        xSql = xSql & "AND G_食材廃棄F.メニュー区分 = 2 "
        xSql = xSql & "AND G_食材廃棄F.廃棄区分 	= 1 "
        xSql = xSql & "AND G_食材廃棄F.廃棄数量 	<> 0 "

        '食材コード入力時
        Select Case apintShokuzaiCdKbn
            Case P_CON_MEISAI_SYOKUZAI_VALUE
            	'値指定
            	If apstrShokuzaiCdFrom <> "" Then
            		xSql = xSql & "AND G_食材廃棄F.企業食材CD = ? "
            		Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom, 13)
            	End If
            Case P_CON_MEISAI_SYOKUZAI_VALUES
            	'複数指定
            	If apstrShokuzaiCdFrom <> "" Then
            		xarrTemp = Split(apstrShokuzaiCdFrom, ",")
            		xSql = xSql & "AND G_食材廃棄F.企業食材CD IN ("
            		For xIdx = 0 To UBound(xarrTemp)
            			If xIdx = 0 Then
            				xSql = xSql & "?"
            			Else
            				xSql = xSql & ", ?"
            			End If
            			Call  xParameterList.AddVarchar(Trim(xarrTemp(xIdx)), 13)	
            		Next
            		xSql = xSql & ")"
            	End If
            Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
            	'前方一致指定
            	If apstrShokuzaiCdFrom <> "" Then
            		xSql = xSql & "AND G_食材廃棄F.企業食材CD LIKE ? "
            		Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom & "%", 14)
            	End If
            Case P_CON_MEISAI_SYOKUZAI_FANGE
            	'範囲指定
            	If apstrShokuzaiCdFrom <> "" Then
            		xSql = xSql & "AND G_食材廃棄F.企業食材CD >= ? "
            		Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom, 13)
            	End If
            	
            	If apstrShokuzaiCdTo <> "" Then
            		xSql = xSql & "AND G_食材廃棄F.企業食材CD <= ? "
            		Call  xParameterList.AddVarchar(apstrShokuzaiCdTo, 13)
            	End If
        End Select
        
        '食材名称入力時
        If apstrShokuzaiNm <> "" Then
        	xSql = xSql & "AND M_企業食材.企業食材名称 LIKE ? "
        	Call  xParameterList.AddVarchar("%" & apstrShokuzaiNm & "%", 52)
        End If

        xSql = xSql & "GROUP BY  G_食材廃棄F.廃棄日 "
        xSql = xSql & "			,G_食材廃棄F.店舗CD "
        xSql = xSql & "			,M_店舗.店舗名称 "
        xSql = xSql & "			,G_食材廃棄F.部門CD "
        xSql = xSql & "			,M_部門.部門名称 "
        xSql = xSql & "			,G_食材廃棄F.メニュー区分  "
    End If

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xListCnt, "afInsert_WTG_HaikiIchiran(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	Set xParameterList = Nothing   
	afInsert_WTG_HaikiIchiran = true

End function



function afInsert_WTG_HaikiIchiranMenuList()
'************************************************************************
'*  関数名      : function afInsert_WTG_HaikiIchiranMenuList()
'*  機能概要    : ワークテーブルに登録(ﾒﾆｭｰﾘｽﾄ)
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.3.30 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************	

    afInsert_WTG_HaikiIchiranMenuList = false

    Dim xParameterList
    Dim xListCnt
    Dim xSql
	Dim xResultCode
    Dim xIdx
    Dim xarrTemp
    
    Set xParameterList = New ParameterList
    'ワーク削除
    xSql = ""
    xSql = xSql & " DELETE FROM WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄ"
    xSql = xSql & " WHERE SESSIONID = ?"
    Call xParameterList.AddVarchar(Session.sessionid, 20)
    xSql = xSql & " AND 作成日時 = ?"
    Call xParameterList.AddVarchar(apWkSystemTime, 19)
    xSql = xSql & " AND 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xListCnt, "afInsert_WTG_HaikiIchiranMenuList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

    xParameterList.Clear()

    'ワーク登録
    xSql = ""
    xSql = xSql & "insert into WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄ"
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 廃棄日"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 部門CD"
    xSql = xSql & "     , ﾒﾆｭｰCD ) "

	'★メニュー廃棄を取得する場合
    xSql = xSql & "SELECT DISTINCT ? "
    Call xParameterList.AddVarchar(Session.sessionid, 20)
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(apWkSystemTime, 19)
    xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    xSql = xSql & "     , G_食材廃棄F.廃棄日 "
    xSql = xSql & "     , G_食材廃棄F.店舗CD "
    xSql = xSql & "     , G_食材廃棄F.部門CD "
    xSql = xSql & "     , G_食材廃棄F.ﾒﾆｭｰCD "
    xSql = xSql & "  FROM G_食材廃棄F "
    xSql = xSql & "  LEFT JOIN M_店舗 "
    xSql = xSql & "    ON G_食材廃棄F.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "   AND G_食材廃棄F.企業CD = M_店舗.企業CD "
    xSql = xSql & "  LEFT JOIN M_部門 "
    xSql = xSql & "    ON G_食材廃棄F.部門CD = M_部門.部門CD "
    xSql = xSql & "   AND G_食材廃棄F.店舗CD = M_部門.店舗CD "
    xSql = xSql & "   AND G_食材廃棄F.企業CD = M_部門.企業CD "
    xSql = xSql & "  LEFT JOIN M_企業食材 "
    xSql = xSql & "    ON G_食材廃棄F.企業CD = M_企業食材.企業CD "
    xSql = xSql & "   AND G_食材廃棄F.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "  LEFT JOIN M_ﾒﾆｭｰ"
    xSql = xSql & "    ON M_ﾒﾆｭｰ.企業CD = G_食材廃棄F.企業CD"
    xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD = M_店舗.業態CD"
    xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD = G_食材廃棄F.ﾒﾆｭｰCD"
    xSql = xSql & "  LEFT JOIN M_店舗ﾒﾆｭｰ"
    xSql = xSql & "    ON M_店舗ﾒﾆｭｰ.企業CD = G_食材廃棄F.企業CD"
    xSql = xSql & "   AND M_店舗ﾒﾆｭｰ.店舗CD = G_食材廃棄F.店舗CD"
    xSql = xSql & "   AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = G_食材廃棄F.ﾒﾆｭｰCD"
    xSql = xSql & " WHERE G_食材廃棄F.企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    '店舗条件
    If apstrwkComType = 4 Then
        '◆店舗起動時
        xSql = xSql & "   AND G_食材廃棄F.店舗CD = ? "  	'ログイン店舗CD
        Call xParameterList.AddNumeric(aplngLogonTempoCd, 4, 0)
    Else
        '◆本部起動時
        If apintTempo <> 0 Then
            '店舗が「選択なし以外」の場合
            xSql = xSql & "   AND G_食材廃棄F.店舗CD = ? "
            Call xParameterList.AddNumeric(apintTempo, 4, 0)
        ElseIf apintTempo = 0 AND apintBumon <> 0 Then
            '店舗が「選択なし」AND 部門が「選択なし以外」
            xSql = xSql & "   AND M_部門.部門名称 = ? "
            Call xParameterList.AddVarchar(apintBumonName, 30)
        End If
    End If
    '部門条件
    If apintBumon <> 0 Then 
        '部門が「選択なし以外」の場合
        xSql = xSql & "   AND G_食材廃棄F.部門CD = ? "
        Call xParameterList.AddNumeric(apintBumon, 4, 0)
    End If
    '日付条件
    If apintHaikibiShitei = 0 Then
        '単日指定
        xSql = xSql & "   AND G_食材廃棄F.廃棄日 = ? "
        Call xParameterList.AddVarchar(apstrstrHaikibiFrom, 19)
    Else
        '範囲指定
        xSql = xSql & "   AND G_食材廃棄F.廃棄日 >= ? "
        Call xParameterList.AddVarchar(apstrstrHaikibiFrom, 19)
        xSql = xSql & "   AND G_食材廃棄F.廃棄日 <=  ? "
        Call xParameterList.AddVarchar(apstrstrHaikibiTo, 19)
    End If
    xSql = xSql & "   AND G_食材廃棄F.メニュー区分 = 0 "
    xSql = xSql & "   AND G_食材廃棄F.廃棄区分 	= 0 "
    xSql = xSql & "   AND G_食材廃棄F.廃棄数量 	<> 0 "
    'メニューコード入力時
    Select Case apintMenuCdKbn
        Case P_CON_MEISAI_MENU_VALUE
            '値指定
            If apstrMenuCdFrom <> "" Then
                xSql = xSql & "AND G_食材廃棄F.ﾒﾆｭｰCD = ? "
                Call  xParameterList.AddVarchar(apstrMenuCdFrom, 20)
            End If
        Case P_CON_MEISAI_MENU_VALUES
            '複数指定
            If apstrMenuCdFrom <> "" Then
                xarrTemp = Split(apstrMenuCdFrom, ",")
                xSql = xSql & "AND G_食材廃棄F.ﾒﾆｭｰCD IN ("
                For xIdx = 0 To UBound(xarrTemp)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call  xParameterList.AddVarchar(Trim(xarrTemp(xIdx)), 20)	
                Next
                xSql = xSql & ")"
            End If
        Case P_CON_MEISAI_MENU_FRONTMATCH
            '前方一致指定
            If apstrMenuCdFrom <> "" Then
                xSql = xSql & "AND G_食材廃棄F.ﾒﾆｭｰCD LIKE ? "
                Call  xParameterList.AddVarchar(apstrMenuCdFrom & "%", 21)
            End If
        Case P_CON_MEISAI_MENU_FANGE
            '範囲指定
            If apstrMenuCdFrom <> "" Then
                xSql = xSql & "AND G_食材廃棄F.ﾒﾆｭｰCD >= ? "
                Call  xParameterList.AddVarchar(apstrMenuCdFrom, 20)
            End If
            If apstrMenuCdTo <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & " G_食材廃棄F.ﾒﾆｭｰCD <= ? "
                Call  xParameterList.AddVarchar(apstrMenuCdTo, 20)
            End If
    End Select
    'メニュー名称入力時
    If apstrMenuNm <> "" Then
        xSql = xSql & "   AND (M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE ? OR M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE ? )"
        Call  xParameterList.AddVarchar("%" & apstrMenuNm & "%", 52)
        Call  xParameterList.AddVarchar("%" & apstrMenuNm & "%", 52)
    End If
    '食材絞込条件に入力が存在する場合
    If (apstrShokuzaiNm <> "") Or (apstrShokuzaiCdFrom <> "") Or (apintShokuzaiCdKbn = P_CON_MEISAI_SYOKUZAI_FANGE And apstrShokuzaiCdTo <> "") Then
        xSql = xSql & "   AND EXISTS "
        xSql = xSql & "        (SELECT *"
        xSql = xSql & "           FROM G_食材廃棄F TMP_抽出"
        xSql = xSql & "           LEFT JOIN M_企業食材 "
        xSql = xSql & "             ON M_企業食材.企業CD = TMP_抽出.企業CD "
        xSql = xSql & "            AND M_企業食材.企業食材CD = TMP_抽出.企業食材CD "
        xSql = xSql & "          WHERE TMP_抽出.企業CD   = G_食材廃棄F.企業CD"
        xSql = xSql & "            AND TMP_抽出.店舗CD   = G_食材廃棄F.店舗CD"
        xSql = xSql & "            AND TMP_抽出.部門CD   = G_食材廃棄F.部門CD"
        xSql = xSql & "            AND TMP_抽出.廃棄日   = G_食材廃棄F.廃棄日"
        xSql = xSql & "            AND TMP_抽出.廃棄区分 = G_食材廃棄F.廃棄区分"
        xSql = xSql & "            AND TMP_抽出.ﾒﾆｭｰ区分 = G_食材廃棄F.ﾒﾆｭｰ区分"
        xSql = xSql & "            AND TMP_抽出.ﾒﾆｭｰCD   = G_食材廃棄F.ﾒﾆｭｰCD"
        Select Case apintShokuzaiCdKbn
            Case P_CON_MEISAI_SYOKUZAI_VALUE
                '値指定
                If apstrShokuzaiCdFrom <> "" Then
                    xSql = xSql & "            AND TMP_抽出.企業食材CD = ? "
                    Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom, 13)
                End If
            Case P_CON_MEISAI_SYOKUZAI_VALUES
                '複数指定
                If apstrShokuzaiCdFrom <> "" Then
                    xarrTemp = Split(apstrShokuzaiCdFrom, ",")
                    xSql = xSql & "            AND TMP_抽出.企業食材CD IN ("
                    For xIdx = 0 To UBound(xarrTemp)
                        If xIdx = 0 Then
                        xSql = xSql & "?"
                        Else
                        xSql = xSql & ", ?"
                        End If
                        Call  xParameterList.AddVarchar(Trim(xarrTemp(xIdx)), 13)	
                    Next
                    xSql = xSql & ")"
                End If
            Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
                '前方一致指定
                If apstrShokuzaiCdFrom <> "" Then
                xSql = xSql & "            AND TMP_抽出.企業食材CD LIKE ? "
                Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom & "%", 14)
                End If
            Case P_CON_MEISAI_SYOKUZAI_FANGE
                '範囲指定
                If apstrShokuzaiCdFrom <> "" Then
                    xSql = xSql & "            AND TMP_抽出.企業食材CD >= ? "
                    Call  xParameterList.AddVarchar(apstrShokuzaiCdFrom, 13)
                End If
                If apstrShokuzaiCdTo <> "" Then
                xSql = xSql & "            AND TMP_抽出.企業食材CD <= ? "
                Call  xParameterList.AddVarchar(apstrShokuzaiCdTo, 13)
                End If
        End Select
        '食材名称入力時
        If apstrShokuzaiNm <> "" Then
            xSql = xSql & "            AND (M_企業食材.企業食材名称 LIKE ? OR M_企業食材.企業食材ｶﾅ名称 LIKE ?)"
            Call  xParameterList.AddVarchar("%" & apstrShokuzaiNm & "%", 52)
            Call  xParameterList.AddVarchar("%" & apstrShokuzaiNm & "%", 52)
        End If
        xSql = xSql & "        )"
    End If

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xListCnt, "afInsert_WTG_HaikiIchiranMenuList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing   
	afInsert_WTG_HaikiIchiranMenuList = true

End function


function afMeisai_Hyouji()
'************************************************************************
'*  関数名      : function afMeisai_Hyouji()
'*  機能概要    : 明細表示
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: Rev 13.10.8 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************	

	afMeisai_Hyouji = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
    Dim xResultCode

	Set xParameterList = New ParameterList
	
   	xSql = ""
   	xSql = xSql & " SELECT   廃棄日 "
   	xSql = xSql & "			,店舗CD "
   	xSql = xSql & "			,店舗名称 "
   	xSql = xSql & "			,部門CD "
   	xSql = xSql & "			,部門名称 "
   	xSql = xSql & "			,SUM(メニュー廃棄金額) "
   	xSql = xSql & "			,SUM(半製品廃棄金額) "
   	xSql = xSql & "			,SUM(食材廃棄金額) "
   	xSql = xSql & "			,SUM(IsNull(メニュー廃棄金額,0)) + SUM(IsNull(半製品廃棄金額,0)) + SUM(IsNull(食材廃棄金額,0)) as 合計 "
   	xSql = xSql & "  FROM 	WTG_廃棄一覧 "
   	xSql = xSql & " WHERE   SESSIONID = ? "
   		Call xParameterList.AddVarchar(Session.sessionid, 20)
   	xSql = xSql & "	  AND  作成日時 = ? "
   		Call xParameterList.AddVarchar(apWkSystemTime, 19)
   	xSql = xSql & "GROUP BY  廃棄日 "
   	xSql = xSql & "			,店舗CD "
   	xSql = xSql & "			,部門CD "
   	xSql = xSql & "			,店舗名称 "
   	xSql = xSql & "			,部門名称 "
   	xSql = xSql & "ORDER BY  廃棄日 "
   	xSql = xSql & "		  	,店舗CD "
   	xSql = xSql & "			,部門CD "


    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,apintPageHoukou, apintMaxCount,aplngRcdNumber, xListCnt, apListTbl,"afMeisai_Hyouji(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		apintRcdCount = xListCnt 
		apintResult = xResultCode
		afMeisai_Hyouji = true
    Case SQL_DATA_NONE
		apintResult = G_CON_RESULT_CODE_NO_DATA
    Case SQL_DATA_DEL
		apintResult = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
   	
	Set xParameterList = Nothing    
	
End function


function afHaiki_Goukei()
'************************************************************************
'*  関数名      : function afHaiki_Goukei()
'*  機能概要    : 明細表示(廃棄合計金額)
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　	: Rev 13.10.8 新規作成 by 安田
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************	

	afHaiki_Goukei = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
    Dim xResultCode
	Set xParameterList = New ParameterList
	
   	xSql = ""
   	xSql = xSql & " SELECT "
   	xSql = xSql & "		 SUM(IsNull(メニュー廃棄金額,0)) "
   	xSql = xSql & "		,SUM(IsNull(半製品廃棄金額,0)) "
   	xSql = xSql & "		,SUM(IsNull(食材廃棄金額,0)) "
   	xSql = xSql & "		,SUM(IsNull(メニュー廃棄金額,0)) + SUM(IsNull(半製品廃棄金額,0)) + SUM(IsNull(食材廃棄金額,0)) as 合計 "
   	xSql = xSql & " FROM WTG_廃棄一覧 "
   	xSql = xSql & "WHERE SESSIONID = ? "
   		Call xParameterList.AddVarchar(Session.sessionid, 20)
   	xSql = xSql & "  AND 作成日時 = ? "
   		Call xParameterList.AddVarchar(apWkSystemTime, 19)


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, apHaikiGoukeiListTbl, "afHaiki_Goukei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afHaiki_Goukei = true
    Case SQL_DATA_NONE
		apintResult = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing    

End function
%>
<!--ワークテーブル作成日時-->
<input type="hidden" id="hidWkSystemTime"      value="<% = apWkSystemTime %>" />


<%	
'--------------------------------------------------
' 検索処理結果HTMLを作成
'--------------------------------------------------
Sub asCreateHtml_Meisai_Search()

Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置（指定ページNo）
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	
	xMaxCount = apintMaxCount
	xRcdNumber = aplngRcdNumber
	xRcdCount = apintRcdCount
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

<table style="width:800px;">
<%If apintFlug = 0 Then	'◆実行ボタン押下時のみ%>
	<tr><td  class="cell_right">
		<div id="divMeisai_Goukei">
		<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
			<tr>
				<td class="sub_cell_header cell_center" rowspan="2" width="100px">
					廃棄合計金額
				</td>
				<td class="sub_cell_header cell_center" width="100px">
					メニュー
				</td>
				<td class="sub_cell_header cell_center" width="100px">
					半製品
				</td>
				<td class="sub_cell_header cell_center" width="100px">
					食材
				</td>
				<td class="sub_cell_header cell_center" width="100px">
					合計
				</td>
			</tr>
			<tr>
				<td class="sub_cell_field cell_right">
					<%= FormatNumber(apHaikiGoukeiListTbl(P_CON_MEISAI_MENU_GOUKEI,xIdx), False, True, False, True )%>
				</td>
				<td class="sub_cell_field cell_right">
					<%= FormatNumber(apHaikiGoukeiListTbl(P_CON_MEISAI_HANSEIHIN_GOUKEI,xIdx), False, True, False, True )%>
				</td>
				<td class="sub_cell_field cell_right">
					<%= FormatNumber(apHaikiGoukeiListTbl(P_CON_MEISAI_SYOKUZAI_GOUKEI,xIdx), False, True, False, True )%>
				</td>
				<td class="sub_cell_field cell_right">
					<%= FormatNumber(apHaikiGoukeiListTbl(P_CON_MEISAI_GOUKEI_GOUKEI,xIdx), False, True, False, True )%>
				</td>
			</tr>
		</table>
		</div>
	</td></tr>
<%End If%>
<tr><td  class="cell_center">
<div id ="divMeisai_Main">
	<div id="divPageButtons">
	<table style="width:700px;">
		<tr>
			<td width="40px" class="cell_right">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
		 		onclick="asPageMove(this);" />
			</td>
			<td width="40px" class="cell_right">
				<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
				 onclick="asPageMove(this);" />
			</td>
			<td width="130px" class="cell_right">
				<select id="selPage" class="selNum4" onchange="asPageMove(this);" style="vertical-align:middle;">
				<%	For xIdx = 1 To xPageMax %>
					<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
				<%	Next %>
				</select> /<% = xPageMax %>ページ
			</td>
			<td width="50px" class="cell_left">
				（<% = xRcdCount %>件）
			</td>
			<td width="40px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
				 onclick="asPageMove(this);" />
			</td>
			<td width="40px">
				<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
				 onclick="asPageMove(this);" />
			</td>
			<td width="140px" class="cell_right">
				表示件数
				<select id="selMeisai_MaxCount" class="selNum3" onchange="onChange_MaxCount(this.value);">
				<% For xIdx = 0 To UBound(aparrMaxCount) %>
					<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
				<% Next %>
				</select> 件
			</td>
		</tr>
	</table>
	<input type="hidden" id="hidMaxCount"      value="<% = apintMaxCount %>" />
	<input type="hidden" id="hidRcdNumber"     value="<% = aplngRcdNumber %>" />
	<input type="hidden" id="hidPageMax"       value="<% = xPageMax %>" />
	</div>

	<table class="tbl_radius tbl_shadow tbl_border" style="width=100%;">
		<tr>
			<td class="sub_cell_header cell_center" rowspan="2" width="100px">
				廃棄日
			</td>
			<td class="sub_cell_header cell_center" rowspan="2" width="200px">
				店舗
			</td>
			<td class="sub_cell_header cell_center" rowspan="2" width="150px">
				部門
			</td>
			<td class="sub_cell_header cell_center" colspan="4" width="240px">
				廃棄金額
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header cell_center">
				メニュー
			</td>
			<td class="sub_cell_header cell_center">
				半製品
			</td>
			<td class="sub_cell_header cell_center">
				食材
			</td>
			<td class="sub_cell_header cell_center">
				合計
			</td>
		</tr>
		<%for xIdx = 0 to ubound(apListTbl, 2)%>
		<tr>
			<td class="sub_cell_field cell_center" width="100px">
				<span class="forLinkText" onclick="asjSubmit('<%=1 %>','<%= apListTbl(P_CON_MEISAI_HAIKIDAY,xIdx)%>','<%= apListTbl(P_CON_MEISAI_TEMPO_CD,xIdx)%>','<%= apListTbl(P_CON_MEISAI_BUMON_CD,xIdx)%>','');">
				<%= apListTbl(P_CON_MEISAI_HAIKIDAY,xIdx)%></span>
			</td>
			<td class="sub_cell_field cell_left" width="200px">
				<%= apListTbl(P_CON_MEISAI_TEMPO_NAME,xIdx)%>
			</td>
			<td class="sub_cell_field cell_left" width="150px">
				<%= apListTbl(P_CON_MEISAI_BUMON_NAME,xIdx)%>
			</td>
			<td class="sub_cell_field cell_right" width="60px">
				<%If IsNull(apListTbl(P_CON_MEISAI_MENU,xIdx)) Then%>
					&nbsp; 
				<%Else%>
					<span class="forLinkText" onclick="asjSubmit('<%=2 %>','<%= apListTbl(P_CON_MEISAI_HAIKIDAY,xIdx)%>','<%= apListTbl(P_CON_MEISAI_TEMPO_CD,xIdx)%>','<%= apListTbl(P_CON_MEISAI_BUMON_CD,xIdx)%>','0');">
					<%= FormatNumber(apListTbl(P_CON_MEISAI_MENU,xIdx), False, True, False, True )%></span>
				<%End If%>
			</td>
			<td class="sub_cell_field cell_right" width="60px">
				<%If IsNull(apListTbl(P_CON_MEISAI_HANSEIHIN,xIdx)) Then%>
					&nbsp; 
				<%Else%>
					<span class="forLinkText" onclick="asjSubmit('<%=2 %>','<%= apListTbl(P_CON_MEISAI_HAIKIDAY,xIdx)%>','<%= apListTbl(P_CON_MEISAI_TEMPO_CD,xIdx)%>','<%= apListTbl(P_CON_MEISAI_BUMON_CD,xIdx)%>','1');">
					<%= FormatNumber(apListTbl(P_CON_MEISAI_HANSEIHIN,xIdx), False, True, False, True )%></span>
				<%End If%>
			</td>
			<td class="sub_cell_field cell_right" width="60px">
				<%If IsNull(apListTbl(P_CON_MEISAI_SYOKUZAI,xIdx)) Then%>
					&nbsp; 
				<%Else%>
					<span class="forLinkText" onclick="asjSubmit('<%=2 %>','<%= apListTbl(P_CON_MEISAI_HAIKIDAY,xIdx)%>','<%= apListTbl(P_CON_MEISAI_TEMPO_CD,xIdx)%>','<%= apListTbl(P_CON_MEISAI_BUMON_CD,xIdx)%>','2');">
					<%= FormatNumber(apListTbl(P_CON_MEISAI_SYOKUZAI,xIdx), False, True, False, True )%></span>
				<%End If%>
			</td>
			<td class="sub_cell_field cell_right" width="60px">
					<%= FormatNumber(apListTbl(P_CON_MEISAI_GOUKEI,xIdx), False, True, False, True )%>
			</td>
		</tr>
		<%Next%>
	</table>
	<input type="hidden" id="hidShokuzaiCodeKbn"	value="<%=apintShokuzaiCdKbn %>"/>
	<input type="hidden" id="hidShokuzaiCodeFrom"	value="<%=apstrShokuzaiCdFrom %>"/>
	<input type="hidden" id="hidShokuzaiCodeTo"		value="<%=apstrShokuzaiCdTo %>"/>
	<input type="hidden" id="hidShokuzaiName"		value="<%=apstrShokuzaiNm %>"/>
	<input type="hidden" id="hidMenuCodeKbn"		value="<%=apintMenuCdKbn %>"/>
	<input type="hidden" id="hidMenuCodeFrom"		value="<%=apstrMenuCdFrom %>"/>
	<input type="hidden" id="hidMenuCodeTo"			value="<%=apstrMenuCdTo %>"/>
	<input type="hidden" id="hidMenuName"			value="<%=apstrMenuNm %>"/>
	<input type="hidden" id="hidShokuzaiShiteiFlg"  value="<%=apintShokuzaiShiteiFlg %>">
	
	<%'廃棄入力遷移から戻ってきた場合に一覧で初期値セットする値をここで保持する%>
	<input type="hidden" id="hidHaikiShitei"		value="<%=apintHaikibiShitei%>" />
	<input type="hidden" id="hidHaikiFrom"		value="<%=apstrstrHaikibiFrom%>" />
	<input type="hidden" id="hidHaikiTo"			value="<%=apstrstrHaikibiTo%>" />
	<input type="hidden" id="hidHaikiTenpo"		value="<%=apintTempo%>" />
	<input type="hidden" id="hidHaikiBumon"		value="<%=apintBumon%>" />
	<input type="hidden" id="hidHaikiBumonName"	value="<%=apintBumonName%>" />

</div>
</td></tr>
</table>

<%
End Sub
%>
