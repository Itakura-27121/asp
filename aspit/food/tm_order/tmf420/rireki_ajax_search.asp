<%@ Language=VBScript %>
<% Option Explicit %>
<%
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf420/const.asp"-->
<!--#INCLUDE FILE="../tmf420/default_html.asp"-->


<%
'************************************************************************
'*  ファイル名  : rireki_ajax_search.asp
'*  機能概要    : 承認履歴ボタン押下時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 15.03.24 企業食材CD・名称未設定時リンク表示対応 by 内田
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	'■定数宣言
	Const P_CON_COL_RIREKI_STATUS                   = 0     'ステータス
	Const P_CON_COL_RIREKI_K_SYOKUZAICD             = 1     '企業食材CD
	Const P_CON_COL_RIREKI_K_SYOKUZAINM             = 2     '企業食材名称
	Const P_CON_COL_RIREKI_G_SYOKUZAINM             = 3     '業者食材名称
	Const P_CON_COL_RIREKI_KIKAKU                   = 4     '規格
	Const P_CON_COL_RIREKI_SYONIN_ID                = 5     '承認ID
	Const P_CON_COL_RIREKI_SYONIN_DATE              = 6     '承認日時
	Const P_CON_COL_RIREKI_KAKUNIN_ID               = 7     '確認ID
	Const P_CON_COL_RIREKI_KAKUNIN_DATE             = 8     '確認日時
	Const P_CON_COL_RIREKI_HONBUTANKA_OLD           = 9     '本部旧単価
	Const P_CON_COL_RIREKI_TENPOTANKA_OLD           = 10    '店舗旧単価
	Const P_CON_COL_RIREKI_T_TANKAKBN_OLD           = 11    '店舗旧単価適用区分
	Const P_CON_COL_RIREKI_NEWTANKADATE             = 12    '新単価開始日
	Const P_CON_COL_RIREKI_HONBUTANKA_NEW           = 13    '本部新単価
	Const P_CON_COL_RIREKI_TENPOTANKA_NEW           = 14    '店舗新単価
	Const P_CON_COL_RIREKI_T_TANKAKBN_NEW           = 15    '店舗新単価適用区分
	Const P_CON_COL_RIREKI_HACCHU_IRISU             = 16    '発注入数
	Const P_CON_COL_RIREKI_HACCHU_TANNI             = 17    '発注単位
	Const P_CON_COL_RIREKI_TANKA_TANNI              = 18    '単価単位
	Const P_CON_COL_RIREKI_SHIIRESAKI_CHANGE_DATE   = 19    '仕入先変更日時
	'--２価目
	Const P_CON_COL_RIREKI_HONBUTANKA_OLD_SECOND    = 20    '本部旧単価
	Const P_CON_COL_RIREKI_TENPOTANKA_OLD_SECOND    = 21    '店舗旧単価
	Const P_CON_COL_RIREKI_T_TANKAKBN_OLD_SECOND    = 22    '店舗旧単価適用区分
	Const P_CON_COL_RIREKI_NEWTANKADATE_SECOND      = 23    '新単価開始日
	Const P_CON_COL_RIREKI_HONBUTANKA_NEW_SECOND    = 24    '本部新単価
	Const P_CON_COL_RIREKI_TENPOTANKA_NEW_SECOND    = 25    '店舗新単価
	Const P_CON_COL_RIREKI_T_TANKAKBN_NEW_SECOND    = 26    '店舗新単価適用区分
	Const P_CON_COL_RIREKI_HACCHU_IRISU_SECOND      = 27    '発注入数
	Const P_CON_COL_RIREKI_HACCHU_TANNI_SECOND      = 28    '発注単位
	'--３価目
	Const P_CON_COL_RIREKI_HONBUTANKA_OLD_THIRD     = 29    '本部旧単価
	Const P_CON_COL_RIREKI_TENPOTANKA_OLD_THIRD     = 30    '店舗旧単価
	Const P_CON_COL_RIREKI_T_TANKAKBN_OLD_THIRD     = 31    '店舗旧単価適用区分
	Const P_CON_COL_RIREKI_NEWTANKADATE_THIRD       = 32    '新単価開始日
	Const P_CON_COL_RIREKI_HONBUTANKA_NEW_THIRD     = 33    '本部新単価
	Const P_CON_COL_RIREKI_TENPOTANKA_NEW_THIRD     = 34    '店舗新単価
	Const P_CON_COL_RIREKI_T_TANKAKBN_NEW_THIRD     = 35    '店舗新単価適用区分
	Const P_CON_COL_RIREKI_HACCHU_IRISU_THIRD       = 36    '発注入数
	Const P_CON_COL_RIREKI_HACCHU_TANNI_THIRD       = 37    '発注単位
	
	'【履歴表示用ｽﾃｰﾀｽ区分値】
	Const P_CON_RIREKI_STATUS_SHINKI            = 0     '新規
	Const P_CON_RIREKI_STATUS_KOUSHIN           = 1     '更新
	Const P_CON_RIREKI_STATUS_APPROVED          = 2     '承認済
	Const P_CON_RIREKI_STATUS_CHECKED           = 3     '確認済
	Const P_CON_RIREKI_STATUS_REJECTED_SHINKI   = 8     '却下新規
	Const P_CON_RIREKI_STATUS_REJECTED_KOUSHIN  = 9     '却下更新
	
	
	'■変数宣言
	Dim apintDefault_ShoriMode		'処理モード
	Dim apintKensaku				'検索処理結果
	Dim apintShoriKbn               '処理区分【3:履歴検索 4:ダウンロード】
	
	Dim apstrSessionID              'セッションID
	Dim apstrWkCreateTime           'ワーク作成日時
	Dim apTankaSecondDispFlg        '２価目以降表示ﾌﾗｸﾞ
	
	
	Dim xintDirection               'ページ遷移方向【0:そのまま -1:前のページ 1:次のページ】
	Dim xlngRcdNum                  '選択レコード
	Dim xintMaxCount				'表示件数
	Dim xintPageRedispFlg           'ワーク作成判断用（ページ遷移時(再表示時)は作成しない）
	
	Dim xintStatus                  'ステータス
	Dim xstrShiiresaki			    '仕入先
	Dim xstrShiireNM                '仕入先名称
	Dim xstrTaisyoKikan_From		'対象期間・From
	Dim xstrTaisyoKikan_To			'対象期間・To
	Dim xintShokuzaiCDSearchKbn		'食材コード指定区分
	Dim xstrSyokuzaiCD_From			'食材コード・From
	Dim xstrSyokuzaiCD_To			'食材コード・To
	Dim xstrSyokuzaiCDMulti         '食材コード・複数指定
	Dim xstrSyokuzaiNM		        '食材名称
	Dim xintDaibunrui               '大分類コード
	Dim xstrDaibunruiNM             '大分類名称
	Dim xintChubunrui               '中分類コード
	Dim xstrChubunruiNM             '中分類名称
	Dim xintSort                    '表示順
	
	Dim apintSearchResult           '検索結果
	Dim aparrMeisaiData()           '検索データ格納配列
	Dim apMeisaiListCnt             '検索データ件数
	
	Dim objBASP
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection) Then
		Response.End
	End If
	
	'SESSIONIDの取得
	apstrSessionID = Session.SessionID
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName                = cfRequestToCStr("strLogName")
	apintDefault_ShoriMode		= cfRequestToCLng("intShoriMode", P_CON_SHORI_MODE_SYONIN)
	apintShoriKbn				= cfRequestToCLng("intShoriKbn", P_CON_SHORIKBN_KENSAKU)
	xintPageRedispFlg             = cfRequestToCLng("intPageRedispFlg", 0)
	xintDirection           	= cfRequestToCLng("intDirection", 0)
	xlngRcdNum              	= cfRequestToCLng("lngRcdNumber", 0)
	xintMaxCount            	= cfRequestToCLng("intMaxCount", 15)
	xintStatus                  = cfRequestToCLng("intStatus", P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN)
	xstrShiiresaki              = cfRequestToCStr("strShiiresaki")
	xstrTaisyoKikan_From        = cfRequestToCStr("strTaisyoKikanFrom")
	xstrTaisyoKikan_To          = cfRequestToCStr("strTaisyoKikanTo")
	xintShokuzaiCDSearchKbn     = cfRequestToCLng("intShokuzaiCDSearchKbn", P_CON_SEARCH_KUBUN_CODE_SINGLE)
	xstrSyokuzaiCD_From         = cfRequestToCStr("strSyokuzaiCDFrom")
	xstrSyokuzaiCD_To           = cfRequestToCStr("strSyokuzaiCDTo")
	xstrSyokuzaiCDMulti         = cfRequestToCStr("strSyokuzaiCDMulti")
	xstrSyokuzaiNM              = cfRequestToCStrWithBASP("strSyokuzaiNM", objBASP)
	xintDaibunrui               = cfRequestToCLng("intDaibunrui",0)
	xstrDaibunruiNM             = cfRequestToCStrWithBASP("strDainbunruiNM", objBASP)
	xintChubunrui               = cfRequestToCStr("lngChubunrui")
	xstrChubunruiNM             = cfRequestToCStrWithBASP("strChunbunruiNM", objBASP)
	'xintSort                    = cfRequestToCLng("intSort",0)
	Set objBASP = Nothing
	
	'ワーク作成日時の取得
	If xintPageRedispFlg = 0 Then
	    apstrWkCreateTime = cfSetDatetime()
	Else
	    apstrWkCreateTime = cfRequestToCStr("strWkCreateTime")
	End If
	
    Select Case apintShoriKbn
    Case P_CON_SHORIKBN_RIREKI
        If xintPageRedispFlg = 0 And xintDirection = 0 Then
            Call csCollectOperationLog("承認履歴")
        End If
    Case P_CON_SHORIKBN_DOWNLOAD
        Call csCollectOperationLog("ダウンロード")
    End Select
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asRireki_ajax_searchMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintKensaku
	    Case P_CON_MEISAI_KENSAKU_ERROR		 'エラー発生
		    Response.Write("err")
	    
	    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE    'エラー（リトライ可能）
		    Response.Write("timeout")
	    
	    Case P_CON_MEISAI_KENSAKU_NONE       '検索結果無し
	        Response.Write("data_none")
	    
	    Case P_CON_MEISAI_KENSAKU_SUCCESS	 '検索成功
	        If apintShoriKbn = P_CON_SHORIKBN_RIREKI Then
	            If xintPageRedispFlg = 0 Then
	                Call asCreateHtml_SearchResultDiv()
	            Else
	                Call asCreateHtml_PgaeButton_Rireki()
	                Call asCreateHtml_RirekiMeisai()
	            End If
	        Else
	            Call asCreateJavascript_Download()
	        End If
	    
	End Select

Sub asRireki_ajax_searchMain()
'************************************************************************
'*  関数名      : Sub asMeisai_Search_ajaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev 13.11.19 新規作成 by 森川
'************************************************************************

    If xintPageRedispFlg = 0 Then
        'ワークテーブルの作成
        If Not afInsertWk_RirekiData() Then
            Exit Sub
        End If
        
        If xstrShiiresaki <> 0 then
            '仕入先名の取得(検索条件部表示用)
            If Not afGetShiireName() Then
                Exit Sub
            End If
        End If
    End If
    
    If apintShoriKbn = P_CON_SHORIKBN_RIREKI Then
    '履歴表示処理時    
        '--検索データの取得
        If Not afGetRirekiData() Then
            Exit Sub
        End If
    Else
    'ダウンロード処理時
        '--２価目以降表示ﾌﾗｸﾞの取得
        If Not afGetTankaScondFlg() Then
            Exit Sub
        End If
    End If

    apintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS

End Sub

Function afInsertWk_RirekiData()
'************************************************************************
'*  関数名      : Function afInsertWk_RirekiData()
'*  機能概要    : 履歴明細をワークに登録
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
    Dim xarrShiire
    Dim xarrSyokuzai

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xIdx
    Dim xVal
    Dim xintCnt
    
    afInsertWk_RirekiData = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " INSERT INTO WTM_業者企業食材_承認履歴 ("
    xSql = xSql & " SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",ID "
    xSql = xSql & ",ステータス "
    xSql = xSql & ",企業食材CD "
	xSql = xSql & ",企業食材名称 "
	xSql = xSql & ",業者食材名称 "
	xSql = xSql & ",規格 "
	xSql = xSql & ",承認ID "
	xSql = xSql & ",承認日時 "
	xSql = xSql & ",確認ID "
	xSql = xSql & ",確認日時 "
	'--１価目
	xSql = xSql & ",本部旧単価 "
	xSql = xSql & ",店舗旧単価 "
	xSql = xSql & ",店舗旧単価適用区分 "
	xSql = xSql & ",新単価開始日 "
	xSql = xSql & ",本部新単価 "
	xSql = xSql & ",店舗新単価 "
	xSql = xSql & ",店舗新単価適用区分 "
	xSql = xSql & ",発注入数 "
	xSql = xSql & ",発注単位名称 "
	xSql = xSql & ",単価単位名称 "
	xSql = xSql & ",仕入先変更日時 "
	'--２価目
	xSql = xSql & ",本部旧単価2 "
	xSql = xSql & ",店舗旧単価2 "
	xSql = xSql & ",店舗旧単価適用区分2 "
	xSql = xSql & ",新単価開始日2 "
	xSql = xSql & ",本部新単価2 "
	xSql = xSql & ",店舗新単価2 "
	xSql = xSql & ",店舗新単価適用区分2 "
    xSql = xSql & ",発注入数2 "
    xSql = xSql & ",発注単位名称2 "
    '--３価目
	xSql = xSql & ",本部旧単価3 "
	xSql = xSql & ",店舗旧単価3 "
	xSql = xSql & ",店舗旧単価適用区分3 "
	xSql = xSql & ",新単価開始日3 "
	xSql = xSql & ",本部新単価3 "
	xSql = xSql & ",店舗新単価3 "
	xSql = xSql & ",店舗新単価適用区分3 "
    xSql = xSql & ",発注入数3 "
    xSql = xSql & ",発注単位名称3 "
    '--M_業者企業食材_承認履歴・更新日時
    xSql = xSql & ",更新日時 "
	xSql = xSql & " ) "
    
    '**取得項目**=============================================================================================
    xSql = xSql & " SELECT "
    xSql = xSql & " ? AS SESSIONID "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & ",? AS 作成日時 "
        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	    '作成日時…Varchar(19)
    xSql = xSql & ",M_業者企業食材_承認履歴.ID "
    xSql = xSql & ",M_業者企業食材_承認履歴.ステータス "
	xSql = xSql & ",M_業者企業食材_承認履歴.企業食材CD "
	xSql = xSql & ",M_業者企業食材_承認履歴.企業食材名称 "
	xSql = xSql & ",M_業者企業食材_承認履歴.業者食材名称 "
	xSql = xSql & ",M_業者企業食材_承認履歴.規格 "
	xSql = xSql & ",M_業者企業食材_承認履歴.承認ID "
	xSql = xSql & ",M_業者企業食材_承認履歴.承認日時 "
	xSql = xSql & ",M_業者企業食材_承認履歴.確認ID "
	xSql = xSql & ",M_業者企業食材_承認履歴.確認日時 "
	'--１価目
	xSql = xSql & ",M_業者企業食材_承認履歴.本部旧単価 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗旧単価 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗旧単価適用区分 "
	xSql = xSql & ",M_業者企業食材_承認履歴.新単価開始日 "
	xSql = xSql & ",M_業者企業食材_承認履歴.本部新単価 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗新単価 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗新単価適用区分 "
	xSql = xSql & ",M_業者企業食材_承認履歴.発注入数 "
	xSql = xSql & ",発注単位_１価目.単位名称 AS 発注単位 "
	xSql = xSql & ",単価単位_１価目.単位名称 AS 単価単位 "
	xSql = xSql & ",M_業者企業食材_承認履歴.仕入先変更日時 "
	'--２価目
	xSql = xSql & ",M_業者企業食材_承認履歴.本部旧単価2 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗旧単価2 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗旧単価適用区分2 "
	xSql = xSql & ",M_業者企業食材_承認履歴.新単価開始日2 "
	xSql = xSql & ",M_業者企業食材_承認履歴.本部新単価2 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗新単価2 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗新単価適用区分2 "
    xSql = xSql & ",M_業者企業食材_承認履歴.発注入数2 "
    xSql = xSql & ",発注単位_２価目.単位名称 AS 発注単位2 "
    '--３価目
	xSql = xSql & ",M_業者企業食材_承認履歴.本部旧単価3 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗旧単価3 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗旧単価適用区分3 "
	xSql = xSql & ",M_業者企業食材_承認履歴.新単価開始日3 "
	xSql = xSql & ",M_業者企業食材_承認履歴.本部新単価3 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗新単価3 "
	xSql = xSql & ",M_業者企業食材_承認履歴.店舗新単価適用区分3 "
    xSql = xSql & ",M_業者企業食材_承認履歴.発注入数3 "
    xSql = xSql & ",発注単位_３価目.単位名称 AS 発注単位3 "
    '--M_業者企業食材_承認履歴・更新日時
    xSql = xSql & ",M_業者企業食材_承認履歴.更新日時 "
    
    '**From句**=================================================================================
    xSql = xSql & " FROM "
    xSql = xSql & " M_業者企業食材_承認履歴 "
    
    '--M_企業食材のJoin
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_企業食材 "
	xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材_承認履歴.企業CD = M_企業食材.企業CD "		
    xSql = xSql & " AND "
    xSql = xSql & " M_業者企業食材_承認履歴.企業食材CD = M_企業食材.企業食材CD "
    
    '--M_業者企業食材のJoin
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_業者企業食材 "
	xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材_承認履歴.企業CD = M_業者企業食材.企業CD "		
    xSql = xSql & " AND "
    xSql = xSql & " M_業者企業食材_承認履歴.食材ID = M_業者企業食材.食材ID "
    
    '--M_単位のJoin
    '---発注単位_１価目
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " M_単位 AS 発注単位_１価目 "
    xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材_承認履歴.発注単位 = 発注単位_１価目.単位CD "
    '---単価単位
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " M_単位 AS 単価単位_１価目 "
    xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材_承認履歴.単価単位 = 単価単位_１価目.単位CD "
    '---発注単位_２価目
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " M_単位 AS 発注単位_２価目 "
    xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材_承認履歴.発注単位2 = 発注単位_２価目.単位CD "
    '---発注単位_３価目
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " M_単位 AS 発注単位_３価目 "
    xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材_承認履歴.発注単位3 = 発注単位_３価目.単位CD "
    
    '**WHERE条件**=======================================================================================
    xSql = xSql & " WHERE "
	xSql = xSql & " M_業者企業食材_承認履歴.企業CD= ? " 
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
    xSql = xSql & " AND "
    '--更新日時が対象期間内
	xSql = xSql & " (M_業者企業食材_承認履歴.更新日時 BETWEEN ? AND ? ) "
	    Call xParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
	    Call xParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
	    
	'--検索条件入力内容-----------------
	'--ステータス
	If xintStatus <> P_CON_STATUS_ALL Then
	    xSql = xSql & " AND "
	    xSql = xSql & " M_業者企業食材_承認履歴.ステータス IN (? "
	        Select Case xintStatus
	        Case P_CON_STATUS_UNAPPROVED_SHINKI_ONLY
	            Call xParameterList.AddNumeric(P_CON_RIREKI_STATUS_SHINKI, 1, 0)	'ステータス(新規)
	        Case P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY
	            Call xParameterList.AddNumeric(P_CON_RIREKI_STATUS_KOUSHIN, 1, 0)	'ステータス(更新)
	        Case P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN
	            xSql = xSql & " ,? "
	                Call xParameterList.AddNumeric(P_CON_RIREKI_STATUS_SHINKI, 1, 0)	'ステータス(新規)
	                Call xParameterList.AddNumeric(P_CON_RIREKI_STATUS_KOUSHIN, 1, 0)	'ステータス(更新)
	        Case P_CON_STATUS_UNCHECKED
	            Call xParameterList.AddNumeric(P_CON_RIREKI_STATUS_APPROVED, 1, 0)	'ステータス(承認済)
	        Case P_CON_STATUS_CHECKED
	            Call xParameterList.AddNumeric(P_CON_RIREKI_STATUS_CHECKED, 1, 0)	'ステータス(確認済)
	        Case P_CON_STATUS_REJECT
	            xSql = xSql & " ,? "
	            Call xParameterList.AddNumeric(P_CON_RIREKI_STATUS_REJECTED_SHINKI, 1, 0)	'ステータス(却下新規)	 
	            Call xParameterList.AddNumeric(P_CON_RIREKI_STATUS_REJECTED_KOUSHIN, 1, 0)	'ステータス(却下更新)		                       
	        End Select
	    xSql = xSql & " )"
	End If
	
	'--仕入先CD
	If xstrShiiresaki <> 0 Then
		xarrShiire = Split(xstrShiiresaki,",")
		xSql = xSql & " AND "
        xSql = xSql & " M_業者企業食材_承認履歴.業者CD IN ( "
            For xIdx = 0 To Ubound(xarrShiire)-1
	            'パラメータ入力用に値をセット
	            xVal = CLng(xarrShiire(xIdx))
	            xSql = xSql & "?,"
	                Call xParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0)
	        Next
	        xVal = CLng(xarrShiire(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0)
	End If
	
	'--食材CD
	Select Case xintShokuzaiCDSearchKbn
	Case P_CON_SEARCH_KUBUN_CODE_SINGLE
	'値指定
		If xstrSyokuzaiCD_From <> "" Then
			xSql = xSql & " AND "
	        xSql = xSql & " M_業者企業食材_承認履歴.企業食材CD = ? "
	            Call xParameterList.AddVarchar(xstrSyokuzaiCD_From,13)	'食材CD…Varchar(13)
	    End If
	Case P_CON_SEARCH_KUBUN_CODE_MULTI
	'複数指定
		If xstrSyokuzaiCDMulti <> "" Then
			xarrSyokuzai = Split(Replace(xstrSyokuzaiCDMulti,vbCrLf,vbLf),vbLf)
			xSql = xSql & " AND "
	        xSql = xSql & " M_業者企業食材_承認履歴.企業食材CD IN ( "
	        For xIdx = 0 To Ubound(xarrSyokuzai)-1
	            'パラメータ入力用に値をセット
	            xVal = CStr(xarrSyokuzai(xIdx))
	            xSql = xSql & "?,"
	                Call xParameterList.AddVarchar(xVal,13)	'食材CD…Varchar(13)
	        Next
	        xVal = CStr(xarrSyokuzai(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddVarchar(xVal,13)	'食材CD…Varchar(13)
	    End If       
	Case P_CON_SEARCH_KUBUN_CODE_FORWARD
	'前方一致
		If xstrSyokuzaiCD_From <> "" Then
			xSql = xSql & " AND "
	        xSql = xSql & " M_業者企業食材_承認履歴.企業食材CD like ? "
	        	Call xParameterList.AddVarchar(xstrSyokuzaiCD_From & "%",14)	'食材CD…Varchar(13)
	    End If
	Case P_CON_SEARCH_KUBUN_CODE_RANGE
	'範囲指定
		If xstrSyokuzaiCD_From <> "" And xstrSyokuzaiCD_To <>"" Then
			xSql = xSql & " AND "
	        xSql = xSql & " M_業者企業食材_承認履歴.企業食材CD BETWEEN ? AND ? "
	        	Call xParameterList.AddVarchar(xstrSyokuzaiCD_From,13)	'食材CD…Varchar(13)
	        	Call xParameterList.AddVarchar(xstrSyokuzaiCD_To,13)	'食材CD…Varchar(13)
	    Else
	    	If xstrSyokuzaiCD_From <> "" Then
	    		xSql = xSql & " AND "
	        	xSql = xSql & " M_業者企業食材_承認履歴.企業食材CD >= ? "
	        		Call xParameterList.AddVarchar(xstrSyokuzaiCD_From,13)	'食材CD…Varchar(13)
	        Else
	        	If xstrSyokuzaiCD_To <> "" Then
	        		xSql = xSql & " AND "
	        		xSql = xSql & " M_業者企業食材_承認履歴.企業食材CD <= ? "
	        			Call xParameterList.AddVarchar(xstrSyokuzaiCD_To,13)	'食材CD…Varchar(13)
	        	End If
	        End If
	    End If
	End Select
	
	'--食材名称
	If xstrSyokuzaiNM <> "" Then
		xSql = xSql & " AND "
	    xSql = xSql & " ( M_業者企業食材_承認履歴.企業食材名称 like ? "
			Call xParameterList.AddVarchar("%" & xstrSyokuzaiNM & "%",52)	'食材名称…Varchar(52)
		xSql = xSql & " OR "
		xSql = xSql & " M_業者企業食材.企業食材ｶﾅ名称 like ? ) "
			Call xParameterList.AddVarchar("%" & xstrSyokuzaiNM & "%",52)	'食材名称…Varchar(52)
		
	End If
	
	'--大分類
	If CLng(right(xintChubunrui,4)) = 0 And xintDaibunrui <> 0 Then
		xSql = xSql & " AND "
	    xSql = xSql & " ( M_業者企業食材.大分類CD = ? "
	    	Call xParameterList.AddNumeric(xintDaibunrui, 4, 0)	'大分類CD
        xSql = xSql & " OR "
        xSql = xSql & " M_企業食材.大分類CD = ? ) "
            Call xParameterList.AddNumeric(xintDaibunrui, 4, 0)	'大分類CD	    	        
	End If
	
	'--中分類
	If CLng(right(xintChubunrui,4)) <> 0 then
		xSql = xSql & " AND ( "
	    xSql = xSql & " ( M_業者企業食材.大分類CD = ? "
	    	Call xParameterList.AddNumeric(CLng(left(xintChubunrui,4)), 4, 0)	'大分類CD
	    xSql = xSql & " OR "
	    xSql = xSql & " M_企業食材.大分類CD = ? ) "
	        Call xParameterList.AddNumeric(CLng(left(xintChubunrui,4)), 4, 0)	'大分類CD
	    xSql = xSql & " AND "
	    xSql = xSql & " ( M_業者企業食材.中分類CD = ? "
	        Call xParameterList.AddNumeric(CLng(right(xintChubunrui,4)), 4, 0)	'中分類CD
	    xSql = xSql & " OR "
	    xSql = xSql & " M_企業食材.中分類CD = ? ) "
	    	Call xParameterList.AddNumeric(CLng(right(xintChubunrui,4)), 4, 0)	'中分類CD
	    xSql = xSql & " ) "
	End If
	
    xResultCode = cfExecuteSql_CPT(xSql,xParameterList,xintCnt,"afInsertWk_RirekiData(rireki_ajax_search.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If cfSystemRetryPossible(xResultCode) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Exit Function
    End Select
    
    If xintCnt = 0 Then
        apintKensaku = P_CON_MEISAI_KENSAKU_NONE
        Exit Function
    End If
	  
    Set xParameterList = Nothing
    
    afInsertWk_RirekiData = True


End Function

Function afGetShiireName()
'************************************************************************
'*  関数名      : Function afGetShiireName()
'*  機能概要    : 検索条件部表示用に仕入先略称を取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
    Dim xarrShiire
    Dim xResultCode
    
    Dim xSql
    Dim xParameterList
    
    afGetShiireName = False
    
    xarrShiire = Split(xstrShiiresaki,",")
    
    Set xParameterList = New ParameterList
    
    xSql = "" 
    xSql = xSql & " SELECT "
    xSql = xSql & " 仕入先略称 "
    xSql = xSql & " FROM M_仕入先 "
    xSql = xSql & " WHERE "
    xSql = xSql & " M_仕入先.仕入先CD = ? "
    Call xParameterList.AddNumeric(xarrShiire(0),8,0)	'仕入先CD…Numeric(8,0)
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xstrShiireNM, "afGetShiireName(rireki_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetShiireName = True

End Function

Function afGetRirekiData()
'************************************************************************
'*  関数名      : Function afGetRirekiData()
'*  機能概要    : 履歴明細を取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    
    afGetRirekiData = False

    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT "
    '**取得項目**=============================================================================================
    xSql = xSql & " WTM_業者企業食材_承認履歴.ステータス "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.企業食材CD "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.企業食材名称 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.業者食材名称 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.規格 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.承認ID "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.承認日時 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.確認ID "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.確認日時 "
	'--１価目
	xSql = xSql & ",WTM_業者企業食材_承認履歴.本部旧単価 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗旧単価 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗旧単価適用区分 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.新単価開始日 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.本部新単価 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗新単価 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗新単価適用区分 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.発注入数 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.発注単位名称 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.単価単位名称 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.仕入先変更日時 "
	'--２価目
	xSql = xSql & ",WTM_業者企業食材_承認履歴.本部旧単価2 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗旧単価2 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗旧単価適用区分2 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.新単価開始日2 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.本部新単価2 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗新単価2 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗新単価適用区分2 "
    xSql = xSql & ",WTM_業者企業食材_承認履歴.発注入数2 "
    xSql = xSql & ",WTM_業者企業食材_承認履歴.発注単位名称2 "
    '--３価目
	xSql = xSql & ",WTM_業者企業食材_承認履歴.本部旧単価3 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗旧単価3 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗旧単価適用区分3 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.新単価開始日3 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.本部新単価3 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗新単価3 "
	xSql = xSql & ",WTM_業者企業食材_承認履歴.店舗新単価適用区分3 "
    xSql = xSql & ",WTM_業者企業食材_承認履歴.発注入数3 "
    xSql = xSql & ",WTM_業者企業食材_承認履歴.発注単位名称3 "
    
    '**From句**=================================================================================
    xSql = xSql & " FROM "
    xSql = xSql & " WTM_業者企業食材_承認履歴 "
    
    '**WHERE条件**=======================================================================================
    xSql = xSql & " WHERE "
    xSql = xSql & " WTM_業者企業食材_承認履歴.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & " WTM_業者企業食材_承認履歴.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	    '作成日時…Varchar(19)
        
    '**表示順**=======================================================================================
	xSql = xSql & " ORDER BY "		
    xSql = xSql & " WTM_業者企業食材_承認履歴.企業食材CD "
    xSql = xSql & ",WTM_業者企業食材_承認履歴.更新日時 DESC "
    
    apintSearchResult = cfSelectPageData_CPT(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"afGetRirekiData(rireki_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE, SQL_DATA_DEL
        Set xParameterList = Nothing
        apintKensaku = P_CON_MEISAI_KENSAKU_NONE
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If cfSystemRetryPossible(apintSearchResult) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing

    afGetRirekiData = True
    
End Function

Function afGetTankaScondFlg()
'************************************************************************
'*  関数名      : Function afGetTankaScondFlg()
'*  機能概要    : ２価目以降表示ﾌﾗｸﾞを取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : ダウンロード時の２価目以降の表示判断用
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xIdx
    Dim xTmpTbl()
    Dim xTmpCnt
    
    afGetTankaScondFlg = False

    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " WTM_業者企業食材_承認履歴.本部旧単価2 "
    xSql = xSql & " FROM "
    xSql = xSql & " WTM_業者企業食材_承認履歴 "
    xSql = xSql & " WHERE "
    xSql = xSql & " WTM_業者企業食材_承認履歴.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & " WTM_業者企業食材_承認履歴.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	    '作成日時…Varchar(19)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTmpCnt, xTmpTbl, "afGetTankaScondFlg(rireki_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
	
	
	'２価目以降表示ﾌﾗｸﾞの取得
	apTankaSecondDispFlg = 0
	For xIdx = 0 To UBound(xTmpTbl,2)
	    If IsNull(xTmpTbl(0,xIdx)) = False Then
	         apTankaSecondDispFlg = 1
	    End If
	Next


    afGetTankaScondFlg = True
    
End Function

Sub asCreateHtml_SearchResultDiv()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SearchResultDiv() 
'*  機能概要    : 検索結果部(divMeisai)のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'************************************************************************
    Dim xStatusLbl
    Dim xShiireLbl
    Dim xArrShiire
    Dim xFromDayLbl
    Dim xToDayLbl
    Dim xYoubi
    Dim xDaibunruiLbl
    Dim xChubunruiLbl
    
    '◆ステータス
    Select Case xintStatus
    Case P_CON_STATUS_ALL
        xStatusLbl = "全件"
    Case P_CON_STATUS_UNAPPROVED_SHINKI_ONLY
        xStatusLbl = "未承認（新規のみ）"
    Case P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY
        xStatusLbl = "未承認（更新のみ）"
    Case P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN
        xStatusLbl = "未承認（新規／更新）"
    Case P_CON_STATUS_UNCHECKED
        xStatusLbl = "未確認"
    Case P_CON_STATUS_CHECKED
        xStatusLbl = "確認済"
    Case P_CON_STATUS_REJECT
        xStatusLbl = "却下"              
    End Select
    
    '◆仕入先
    If xstrShiiresaki = 0 Then
        xShiireLbl = "選択無し"
    Else
        xarrShiire = Split(xstrShiiresaki,",")       
        xShiireLbl = xarrShiire(0) & "&nbsp;&nbsp;" & xstrShiireNM
        If UBound(xarrShiire) <> 0 Then
            xShiireLbl = xShiireLbl & "&nbsp;他" & UBound(xarrShiire) & "仕入先"
        End If 
    End If    
    
    
    '◆対象期間
    '--From
    xFromDayLbl = left(xstrTaisyoKikan_From,4) & "年" & mid(xstrTaisyoKikan_From,6,2) & "月" & right(xstrTaisyoKikan_From,2) & "日("
    xFromDayLbl = xFromDayLbl & WeekDayName(Weekday(xstrTaisyoKikan_From), True) & ")"
    '--To
    xToDayLbl = left(xstrTaisyoKikan_To,4) & "年" & mid(xstrTaisyoKikan_To,6,2) & "月" & right(xstrTaisyoKikan_To,2) & "日("
    xToDayLbl = xToDayLbl & WeekDayName(Weekday(xstrTaisyoKikan_To), True) & ")"
    
    '◆大分類
    If xintDaibunrui = 0 Then
        xDaibunruiLbl = "選択無し"
    Else
        xDaibunruiLbl = xintDaibunrui & "&nbsp;&nbsp;" & xstrDaibunruiNM
    End If
    
    '◆中分類
    If CLng(right(xintChubunrui,4)) = 0 Then
        xChubunruiLbl = "選択無し"
    Else
        xChubunruiLbl = CLng(right(xintChubunrui,4)) & "&nbsp;&nbsp;" & xstrChubunruiNM
    End If


%>
<!--検索実行条件表示部-->
<div id="divMeisai_KensakuJoken" class="divKensakuFrame" style="height:auto; width:800px">
<table width="100%">
    <colgruop>
        <col width="80">
		<col width="20">
		<col width="300">
		<col width="80">
		<col width="20">
		<col width="300">
    </colgruop>
    <tr>
        <td>ステータス</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4" class="cell_left"><%=xStatusLbl%></td>
    </tr>
    <tr>
        <td>仕入先名</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4"><%=xShiireLbl %></td>
    </tr>
    <tr>
        <td>対象期間</td>
        <td>&nbsp;：&nbsp;</td>
        <td colspan="4"><%=xFromDayLbl %>&nbsp;～&nbsp;<%=xToDayLbl %></td>
    </tr>
    <tr>
        <td>大分類名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xDaibunruiLbl %></td>
        <td>中分類名</td>
        <td>&nbsp;：&nbsp;</td>
        <td><%=xChubunruiLbl %></td>
        
    </tr>     

</table>
</div>
<!--データチェック結果表示部-->
<div id="divMeisai_DataCheckResult" >
</div>
<!--明細表示部-->
<div id="divMeisai_Meisai">
<%  Call asCreateHtml_PgaeButton_Rireki()      'ページボタン部のHTML
    Call asCreateHtml_RirekiMeisai()   '明細部のHTML
%>
</div>
<%
End Sub 

Sub asCreateHtml_PgaeButton_Rireki()
'************************************************************************
'*  関数名      : Sub asCreateHtml_PgaeButton_Rireki() 
'*  機能概要    : ボタン部のHTMLを出力する（履歴検索時）
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
	Dim xIdx
	Dim xPage       		'現在ページ
    Dim xPageMax    		'総ページ数
    Dim xVisibleBtnPrev     '前ページボタン・表示ﾌﾗｸﾞ
    Dim xVisibleBtnNext     '次ページボタン・表示ﾌﾗｸﾞ
    
    '◆ページ遷移ボタンの設定
    '--現在ページ
    xPage = CLng(xlngRcdNum)/CLng(xintMaxCount) + 1
    '--総ページ数
    xPageMax = (CLng(apMeisaiListCnt) + CLng(xintMaxCount) -1 ) \CLng(xintMaxCount)
    '--ボタン表示制御
    If apintSearchResult = BUTTON_BACK Or apintSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apintSearchResult = BUTTON_NEXT Or apintSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>

<!--ページボタン表示部-->
<div id="divMeisaiPageButtons">
	<table>
	<tr>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asReDisplay_Rireki(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asReDisplay_Rireki(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selRireki_Page" class="selNum4" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = apMeisaiListCnt %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asReDisplay_Rireki(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asReDisplay_Rireki(this);" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selRireki_MaxCount" class="selNum3" >
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<%= aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<!--ページ遷移用hidden項目-->
	<input type="hidden" id="hidMeisai_RcdNumber" name="hidMeisai_RcdNumber" value = "<%=xlngRcdNum %>" >
	<input type="hidden" id="hidMeisai_MaxCount" name="hidMeisai_MaxCount" value = "<%=xintMaxCount %>" >	
	<input type="hidden" id="hidMeisai_PageMax" name="hidMeisai_PageMax" value = "<%=xPageMax %>">
	<input type="hidden" id="hidMeisai_SelectedPage" name="hidMeisai_SelectedPage" value = "<%=xPage %>">
	<input type="hidden" id="hidMeisai_DataCnt" name="hidMeisai_DataCnt" value = "<%'=UBound(aparrMeisaiData,2) %>">
	<input type="hidden" id="hidWkCreateTime" name="hidWkCreateTime" value = "<%=apstrWkCreateTime %>">
	</div>


<%
End Sub


Sub asCreateHtml_RirekiMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_RirekiMeisai() 
'*  機能概要    : 履歴検索結果のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.03.24 企業食材CD・名称未設定時リンク表示対応 by 内田
'************************************************************************    
    Dim xWidth					'テーブルの幅
	Dim xTankaSecondDispFlg		'２価目以降表示ﾌﾗｸﾞ
	
	Dim xStatusLbl              'ステータス（表示用）
	Dim xTankaStartDate			'新単価開始日
	Dim xHonbuTanka				'本部単価
	Dim xHonbuTankaNew			'本部新単価
	Dim xTenpoTanka				'店舗単価
	Dim xTenpoTankaVal			'店舗単価計算結果
	Dim xTenpoTankaNew			'店舗新単価
	Dim xTenpoTankaNewVal		'店舗新単価計算結果
	Dim xTankaTekiyouKbn		'単価適用区分
	Dim xTankaTekiyouKbnLbl		'単価適用区分ラベル
	Dim xTankaTekiyouKbnNew		'新単価適用区分
	Dim xTankaTekiyouKbnNewLbl	'新単価適用区分ラベル
	Dim xHacchuIrisu            '発注入数
	
	'--２価目以降を表示する場合のみ使用
	'---２価目
	Dim xTankaStartDate_Second			'新単価開始日（２価目）
	Dim xHonbuTanka_Second				'本部単価（２価目）
	Dim xHonbuTankaNew_Second			'本部新単価（２価目）
	Dim xTenpoTanka_Second				'店舗単価（２価目）
	Dim xTenpoTankaVal_Second			'店舗単価計算結果（２価目）
	Dim xTenpoTankaNew_Second			'店舗新単価（２価目）
	Dim xTenpoTankaNewVal_Second		'店舗新単価計算結果（２価目）
	Dim xTankaTekiyouKbn_Second			'単価適用区分（２価目）
	Dim xTankaTekiyouKbnLbl_Second		'単価適用区分ラベル（２価目）
	Dim xTankaTekiyouKbnNew_Second		'新単価適用区分（２価目）
	Dim xTankaTekiyouKbnNewLbl_Second	'新単価適用区分ラベル（２価目）
	Dim xHacchuIrisu_Second             '発注入数（２価目）
	'---３価目
	Dim xTankaStartDate_Third			'新単価開始日（３価目）
	Dim xHonbuTanka_Third				'本部単価（３価目）
	Dim xHonbuTankaNew_Third			'本部新単価（３価目）
	Dim xTenpoTanka_Third				'店舗単価（３価目）
	Dim xTenpoTankaVal_Third			'店舗単価計算結果（３価目）
	Dim xTenpoTankaNew_Third			'店舗新単価（３価目）
	Dim xTenpoTankaNewVal_Third			'店舗新単価計算結果（３価目）
	Dim xTankaTekiyouKbn_Third			'単価適用区分（３価目）
	Dim xTankaTekiyouKbnLbl_Third		'単価適用区分ラベル（３価目）
	Dim xTankaTekiyouKbnNew_Third		'新単価適用区分（３価目）
	Dim xTankaTekiyouKbnNewLbl_Third	'新単価適用区分ラベル（３価目）
	Dim xHacchuIrisu_Third              '発注入数（３価目）
	
	Dim xIdx
	
	
	'２価目以降表示ﾌﾗｸﾞの判定
	xTankaSecondDispFlg = 0
	For xIdx = 0 To UBound(aparrMeisaiData,2)
		If IsNull(aparrMeisaiData(P_CON_COL_RIREKI_HONBUTANKA_OLD_SECOND,xIdx)) = False Then
			xTankaSecondDispFlg = 1
		End If
	Next
	
	'テーブルの幅の設定
	If xTankaSecondDispFlg = 1 Then
		xWidth = 3120
	Else
		xWidth = 1980
	End If
%>

<!--明細表示部-->
<table class="tbl_radius tbl_shadow tbl_border" style="width:<%=xWidth%>px; border-top-style:none; border-left-style:none;">

    <colgroup>
	    <col width="60px">
	    <col width="90px">
	    <col width="250px">
	    <col width="250px">
	    <col width="150px">
	    <col width="60px">
	    <col width="140px">
	    <col width="60px">
	    <col width="140px">
	    <!--１価目-->
	    <col width="80px">
	    <col width="80px">
	    <col width="100px">
	    <col width="80px">
	    <col width="80px">
	    <col width="80px">
	    <col width="70px">
	    <col width="70px">
	    <col width="140px">
	    <%If xTankaSecondDispFlg = 1 Then%>
        <!--２価目以降表示する場合▼-->
	        <!--２価目-->
	        <col width="80px">
	        <col width="80px">
	        <col width="100px">
	        <col width="80px">
	        <col width="80px">
	        <col width="80px">
	        <col width="70px">
	        <!--３価目-->
	        <col width="80px">
	        <col width="80px">
	        <col width="100px">
	        <col width="80px">
	        <col width="80px">
	        <col width="80px">
	        <col width="70px">
	    <%End If%>   
	</colgroup>
	
<%If xTankaSecondDispFlg = 1 Then%>
<!--２価目以降表示する場合▼-->
	<tr>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td class="cell_header2 cell_center" colspan="7">２価</td>
		<td class="cell_header2 cell_center" colspan="7">３価</td>
	</tr>
<%End If%>

<tr>
	<td class="cell_header2 cell_center" nowrap>ｽﾃｰﾀｽ</td>
	<td class="cell_header2 cell_center" nowrap>企業食材ｺｰﾄﾞ</td>
	<td class="cell_header2 cell_center" nowrap>企業食材名</td>
	<td class="cell_header2 cell_center" nowrap>業者食材名</td>
	<td class="cell_header2 cell_center" nowrap>規格</td>
	<td class="cell_header2 cell_center" nowrap>承認ID</td>
	<td class="cell_header2 cell_center" nowrap>承認日時</td>
	<td class="cell_header2 cell_center" nowrap>確認ID</td>
	<td class="cell_header2 cell_center" nowrap>確認日時</td>
	<td class="cell_header2 cell_center" nowrap>本部単価</td>
	<td class="cell_header2 cell_center" nowrap>店舗単価</td>
	<td class="cell_header2 cell_center" nowrap>新単価開始日</td>
	<td class="cell_header2 cell_center" nowrap>本部新単価</td>
	<td class="cell_header2 cell_center" nowrap>店舗新単価</td>
	<td class="cell_header2 cell_center" nowrap>発注入数</td>
	<td class="cell_header2 cell_center" nowrap>発注単位</td>
	<td class="cell_header2 cell_center" nowrap>単価単位</td>
	<td class="cell_header2 cell_center" nowrap>仕入先変更日時</td>
	
	<%If xTankaSecondDispFlg = 1 Then%>
	<!--２価目以降表示する場合▼-->
	    <!--２価目-->
	    <td class="cell_header2 cell_center" nowrap>本部単価</td>
	    <td class="cell_header2 cell_center" nowrap>店舗単価</td>
	    <td class="cell_header2 cell_center" nowrap>新単価開始日</td>
	    <td class="cell_header2 cell_center" nowrap>本部新単価</td>
	    <td class="cell_header2 cell_center" nowrap>店舗新単価</td>
	    <td class="cell_header2 cell_center" nowrap>発注入数</td>
	    <td class="cell_header2 cell_center" nowrap>発注単位</td>
	    <!--３価目-->
	    <td class="cell_header2 cell_center" nowrap>本部単価</td>
	    <td class="cell_header2 cell_center" nowrap>店舗単価</td>
	    <td class="cell_header2 cell_center" nowrap>新単価開始日</td>
	    <td class="cell_header2 cell_center" nowrap>本部新単価</td>
	    <td class="cell_header2 cell_center" nowrap>店舗新単価</td>
	    <td class="cell_header2 cell_center" nowrap>発注入数</td>
	    <td class="cell_header2 cell_center" nowrap>発注単位</td>
	<%End If%>
</tr>

<% For xIdx = 0 To Ubound(aparrMeisaiData,2)

    '◆ステータス（表示用）
    Select Case CLng(aparrMeisaiData(P_CON_COL_RIREKI_STATUS,xIdx))
    Case P_CON_RIREKI_STATUS_SHINKI
        xStatusLbl = "新規"
    Case P_CON_RIREKI_STATUS_KOUSHIN
        xStatusLbl = "更新"
    Case P_CON_RIREKI_STATUS_APPROVED
        xStatusLbl = "承認済"
    Case P_CON_RIREKI_STATUS_CHECKED
        xStatusLbl = "確認済"
    Case P_CON_RIREKI_STATUS_REJECTED_SHINKI,P_CON_RIREKI_STATUS_REJECTED_KOUSHIN
        xStatusLbl = "却下"
    End Select

    '◆本部単価等（数値項目）
    xHonbuTanka			= aparrMeisaiData(P_CON_COL_RIREKI_HONBUTANKA_OLD,xIdx)             '本部単価
	xTenpoTanka			= aparrMeisaiData(P_CON_COL_RIREKI_TENPOTANKA_OLD,xIdx)             '店舗単価
	xHonbuTankaNew		= aparrMeisaiData(P_CON_COL_RIREKI_HONBUTANKA_NEW,xIdx)            	'本部新単価
	xTenpoTankaNew		= aparrMeisaiData(P_CON_COL_RIREKI_TENPOTANKA_NEW,xIdx)            	'店舗新単価
	xTankaTekiyouKbn	= CLng(aparrMeisaiData(P_CON_COL_RIREKI_T_TANKAKBN_OLD,xIdx))       '単価適用区分
	xTankaTekiyouKbnNew = CLng(aparrMeisaiData(P_CON_COL_RIREKI_T_TANKAKBN_NEW,xIdx))       '新単価適用区分
	xHacchuIrisu        = aparrMeisaiData(P_CON_COL_RIREKI_HACCHU_IRISU,xIdx)            	'発注入数
	'--店舗(新/旧)単価の計算
	Call asCalcTenpoTanka(xHonbuTanka, xTenpoTanka, xTankaTekiyouKbn, xTenpoTankaVal, xTankaTekiyouKbnLbl)
	Call asCalcTenpoTanka(xHonbuTankaNew, xTenpoTankaNew, xTankaTekiyouKbnNew, xTenpoTankaNewVal, xTankaTekiyouKbnNewLbl)
	'--フォーマット
	xHonbuTanka    		= FormatNumber(cfSetZero(xHonbuTanka),2,-1)
	xTenpoTanka    		= FormatNumber(cfSetZero(xTenpoTanka),2,-1)
	xTenpoTankaVal 		= FormatNumber(cfSetZero(xTenpoTankaVal),2,-1)
	xHonbuTankaNew 		= FormatNumber(cfSetZero(xHonbuTankaNew),2,-1)
	xTenpoTankaNew 		= FormatNumber(cfSetZero(xTenpoTankaNew),2,-1)
	xTenpoTankaNewVal	= FormatNumber(cfSetZero(xTenpoTankaNewVal),2,-1)
	xHacchuIrisu	    = FormatNumber(cfSetZero(xHacchuIrisu),3,-1)
	
    '◆新単価開始日
    xTankaStartDate		= aparrMeisaiData(P_CON_COL_RIREKI_NEWTANKADATE,xIdx)
    '--フォーマット
    If xTankaStartDate = "9999/99/99" then
		xTankaStartDate = ""
	End If
    
    '◆２価目、３価目のデータ取得（２価目以降表示フラグが1の時のみ）
    If xTankaSecondDispFlg = 1 Then
    	'--２価目
    	xHonbuTanka_Second				= aparrMeisaiData(P_CON_COL_RIREKI_HONBUTANKA_OLD_SECOND,xIdx)             
    	xTenpoTanka_Second				= aparrMeisaiData(P_CON_COL_RIREKI_TENPOTANKA_OLD_SECOND,xIdx)             
    	xHonbuTankaNew_Second			= aparrMeisaiData(P_CON_COL_RIREKI_HONBUTANKA_NEW_SECOND,xIdx)            
    	xTenpoTankaNew_Second			= aparrMeisaiData(P_CON_COL_RIREKI_TENPOTANKA_NEW_SECOND,xIdx)            
    	xTankaTekiyouKbn_Second			= aparrMeisaiData(P_CON_COL_RIREKI_T_TANKAKBN_OLD_SECOND,xIdx)
    	xTankaTekiyouKbnNew_Second		= aparrMeisaiData(P_CON_COL_RIREKI_T_TANKAKBN_NEW_SECOND,xIdx)
    	xHacchuIrisu_Second             = aparrMeisaiData(P_CON_COL_RIREKI_HACCHU_IRISU_SECOND,xIdx)
    	'--３価目
    	xHonbuTanka_Third				= aparrMeisaiData(P_CON_COL_RIREKI_HONBUTANKA_OLD_THIRD,xIdx)           
    	xTenpoTanka_Third				= aparrMeisaiData(P_CON_COL_RIREKI_TENPOTANKA_OLD_THIRD,xIdx)           
    	xHonbuTankaNew_Third			= aparrMeisaiData(P_CON_COL_RIREKI_HONBUTANKA_NEW_THIRD,xIdx)          
    	xTenpoTankaNew_Third			= aparrMeisaiData(P_CON_COL_RIREKI_TENPOTANKA_NEW_THIRD,xIdx)          
    	xTankaTekiyouKbn_Third			= aparrMeisaiData(P_CON_COL_RIREKI_T_TANKAKBN_OLD_THIRD,xIdx)
    	xTankaTekiyouKbnNew_Third		= aparrMeisaiData(P_CON_COL_RIREKI_T_TANKAKBN_NEW_THIRD,xIdx)
    	xHacchuIrisu_Third              = aparrMeisaiData(P_CON_COL_RIREKI_HACCHU_IRISU_THIRD,xIdx)
    	
    	If IsNull(xHonbuTanka_Second) = False Then
	    	'--店舗単価，単価適用区分の取得（２価目）
	    	Call asCalcTenpoTanka(xHonbuTanka_Second, xTenpoTanka_Second, xTankaTekiyouKbn_Second, xTenpoTankaVal_Second, xTankaTekiyouKbnLbl_Second)
	    	'--新店舗単価，新単価適用区分の取得（２価目）
	    	Call asCalcTenpoTanka(xHonbuTankaNew_Second, xTenpoTankaNew_Second, xTankaTekiyouKbnNew_Second, xTenpoTankaNewVal_Second, xTankaTekiyouKbnNewLbl_Second)
	    	'--数値のフォーマット
	    	xHonbuTanka_Second    		= FormatNumber(cfSetZero(xHonbuTanka_Second),2,-1)
	    	xTenpoTanka_Second    		= FormatNumber(cfSetZero(xTenpoTanka_Second),2,-1)
	    	xTenpoTankaVal_Second 		= FormatNumber(cfSetZero(xTenpoTankaVal_Second),2,-1)
	    	xHonbuTankaNew_Second 		= FormatNumber(cfSetZero(xHonbuTankaNew_Second),2,-1)
	    	xTenpoTankaNew_Second 		= FormatNumber(cfSetZero(xTenpoTankaNew_Second),2,-1)
	    	xTenpoTankaNewVal_Second	= FormatNumber(cfSetZero(xTenpoTankaNewVal_Second),2,-1)
	    	xHacchuIrisu_Second	        = FormatNumber(cfSetZero(xHacchuIrisu_Second),3,-1)
	        
	    Else
	    	xHonbuTanka_Second            = ""
	    	xTenpoTanka_Second            = ""
	    	xHonbuTankaNew_Second         = ""
	    	xTenpoTankaNew_Second         = ""
	    	xTenpoTankaVal_Second         = ""
	    	xTenpoTankaNewVal_Second      = ""
	    	xTankaTekiyouKbnLbl_Second    = ""
	    	xTankaTekiyouKbnNewLbl_Second = ""
	    	xHacchuIrisu_Second           = ""
	    End If
    	
    	If IsNull(xHonbuTanka_Third) = False Then
	    	'--店舗単価，単価適用区分の取得（３価目）
	    	Call asCalcTenpoTanka(xHonbuTanka_Third, xTenpoTanka_Third, xTankaTekiyouKbn_Third, xTenpoTankaVal_Third, xTankaTekiyouKbnLbl_Third)
	    	'--新店舗単価，新単価適用区分の取得（３価目）
	    	Call asCalcTenpoTanka(xHonbuTankaNew_Third, xTenpoTankaNew_Third, xTankaTekiyouKbnNew_Third, xTenpoTankaNewVal_Third, xTankaTekiyouKbnNewLbl_Third)
	    	'--数値のフォーマット
	    	xHonbuTanka_Third    		= FormatNumber(cfSetZero(xHonbuTanka_Third),2,-1)
	    	xTenpoTanka_Third    		= FormatNumber(cfSetZero(xTenpoTanka_Third),2,-1)
	    	xTenpoTankaVal_Third 		= FormatNumber(cfSetZero(xTenpoTankaVal_Third),2,-1)
	    	xHonbuTankaNew_Third 		= FormatNumber(cfSetZero(xHonbuTankaNew_Third),2,-1)
	    	xTenpoTankaNew_Third 		= FormatNumber(cfSetZero(xTenpoTankaNew_Third),2,-1)
	    	xTenpoTankaNewVal_Third		= FormatNumber(cfSetZero(xTenpoTankaNewVal_Third),2,-1)
	    	xHacchuIrisu_Third	        = FormatNumber(cfSetZero(xHacchuIrisu_Third),3,-1)
	    Else
	    	xHonbuTanka_Third            = ""
	    	xTenpoTanka_Third            = ""
	    	xHonbuTankaNew_Third         = ""
	    	xTenpoTankaNew_Third         = ""
	    	xTenpoTankaVal_Third         = ""
	    	xTenpoTankaNewVal_Third      = ""
	    	xTankaTekiyouKbnLbl_Third    = ""
	    	xTankaTekiyouKbnNewLbl_Third = ""
	    	xHacchuIrisu_Third           = ""
	    End If
	    
    End If
	'◆新単価開始日（２価目）
	xTankaStartDate_Second			= aparrMeisaiData(P_CON_COL_RIREKI_NEWTANKADATE_SECOND,xIdx)
	'--フォーマット
	If xTankaStartDate_Second = "9999/99/99" then
	    xTankaStartDate_Second = ""
	End If
	
	'◆新単価開始日（３価目）
	xTankaStartDate_Third			= aparrMeisaiData(P_CON_COL_RIREKI_NEWTANKADATE_THIRD,xIdx)      
	'--新単価開始日のフォーマット
	If xTankaStartDate_Third = "9999/99/99" then
	    xTankaStartDate_Third = ""
	End If

%>

    <tr>
		<!--ｽﾃｰﾀｽ-->
		<td class = "cell_field cell_center" nowrap>
			<%=xStatusLbl%>
		</td>
		<!--企業食材コード-->
		<td class = "cell_field cell_left" nowrap>
			<% cwStr(aparrMeisaiData(P_CON_COL_RIREKI_K_SYOKUZAICD,xIdx))%>
		</td>
		<!--企業食材名-->
		<td class = "cell_field cell_left" nowrap>
			<% cwStr(aparrMeisaiData(P_CON_COL_RIREKI_K_SYOKUZAINM,xIdx))%>
		</td>
		<!--業者食材名-->
		<td class = "cell_field cell_left" nowrap>
			<% cwStr(aparrMeisaiData(P_CON_COL_RIREKI_G_SYOKUZAINM,xIdx))%>
		</td>
		<!--規格-->
		<td class = "cell_field cell_left" nowrap>
			<% cwStr(aparrMeisaiData(P_CON_COL_RIREKI_KIKAKU,xIdx))%>
		</td>
		<!--承認ID-->
		<td class = "cell_field cell_left" nowrap>
			<%=aparrMeisaiData(P_CON_COL_RIREKI_SYONIN_ID,xIdx)%>
		</td>
		<!--承認日時-->
		<td class = "cell_field cell_center" nowrap>
			<%=aparrMeisaiData(P_CON_COL_RIREKI_SYONIN_DATE,xIdx)%>
		</td>
		<!--確認ID-->
		<td class = "cell_field cell_left" nowrap>
			<%=aparrMeisaiData(P_CON_COL_RIREKI_KAKUNIN_ID,xIdx)%>
		</td>
		<!--確認日時-->
		<td class = "cell_field cell_center" nowrap>
			<%=aparrMeisaiData(P_CON_COL_RIREKI_KAKUNIN_DATE,xIdx)%>
		</td>
		<!--本部単価-->
		<td class = "cell_field cell_right" nowrap>
			<%=xHonbuTanka%>
		</td>
		<!--店舗単価-->
		<td class = "cell_field cell_right" nowrap>
			<%=xTenpoTankaVal%>
		</td>
		<!--新単価開始日-->
		<td class = "cell_field cell_center" nowrap>
			<%=xTankaStartDate%>
		</td>
		<!--本部新単価-->
		<td class = "cell_field cell_right" nowrap>
			<%=xHonbuTankaNew%>
		</td>
		<!--店舗新単価-->
		<td class = "cell_field cell_right" nowrap>
			<%=xTenpoTankaNewVal%>
		</td>
		<!--発注入数-->
		<td class = "cell_field cell_right" nowrap>
			<%=xHacchuIrisu%>
		</td>
		<!--発注単位-->
		<td class = "cell_field cell_center" nowrap>
			<%=aparrMeisaiData(P_CON_COL_RIREKI_HACCHU_TANNI,xIdx)%>
		</td>
		<!--単価単位-->
		<td class = "cell_field cell_center" nowrap>
			<%=aparrMeisaiData(P_CON_COL_RIREKI_TANKA_TANNI,xIdx)%>
		</td>
		<!--仕入先変更日時-->
		<td class = "cell_field cell_center" nowrap>
			<%=aparrMeisaiData(P_CON_COL_RIREKI_SHIIRESAKI_CHANGE_DATE,xIdx)%>
		</td>
		
		<%If xTankaSecondDispFlg = 1 Then%>
		<!--２価目以降表示する場合▼-->
		    <!--２価目-->
		    <!--本部単価（２価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xHonbuTanka_Second%>
		    </td>
		    <!--店舗単価（２価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xTenpoTankaVal_Second%>
		    </td>
		    <!--新単価開始日（２価目）-->
		    <td class = "cell_field cell_center" nowrap>
			    <%=xTankaStartDate_Second%>
		    </td>
		    <!--本部新単価（２価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xHonbuTankaNew_Second%>
		    </td>
		    <!--店舗新単価（２価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xTenpoTankaNewVal_Second%>
		    </td>
		    <!--発注入数（２価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xHacchuIrisu_Second%>
		    </td>
		    <!--発注単位（２価目）-->
		    <td class = "cell_field cell_center" nowrap>
			    <%=aparrMeisaiData(P_CON_COL_RIREKI_HACCHU_TANNI_SECOND,xIdx)%>
		    </td>
		    <!--３価目-->
		    <!--本部単価（３価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xHonbuTanka_Third%>
		    </td>
		    <!--店舗単価（３価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xTenpoTankaVal_Third%>
		    </td>
		    <!--新単価開始日（３価目）-->
		    <td class = "cell_field cell_center" nowrap>
			    <%=xTankaStartDate_Third%>
		    </td>
		    <!--本部新単価（３価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xHonbuTankaNew_Third%>
		    </td>
		    <!--店舗新単価（３価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xTenpoTankaNewVal_Third%>
		    </td>
		    <!--発注入数（３価目）-->
		    <td class = "cell_field cell_right" nowrap>
			    <%=xHacchuIrisu_Third%>
		    </td>
		    <!--発注単位（３価目）-->
		    <td class = "cell_field cell_center" nowrap>
			    <%=aparrMeisaiData(P_CON_COL_RIREKI_HACCHU_TANNI_THIRD,xIdx)%>
		    </td>
		<%End If %>
	</tr>

<%Next %>		

</table>
	
<%
End Sub

Sub asCreateJavascript_Download()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_Download() 
'*  機能概要    : ダウンロード処理用formに値をセットする
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by 森川
'************************************************************************
    Dim xIdx
%>
<script type="text/javascript">
<!--
    $(function() {
        $("#hidSessionID").val("<%=apstrSessionID %>");
        $("#hidCreateTime").val("<%=apstrWkCreateTime %>");
        $("#hidTankaSecondFlg").val("<%=apTankaSecondDispFlg %>");
    })

// -->
</script>
<%End Sub%> 
