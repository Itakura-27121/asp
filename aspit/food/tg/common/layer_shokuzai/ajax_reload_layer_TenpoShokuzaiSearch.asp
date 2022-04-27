<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../common/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/putlog.asp"-->

<!--#INCLUDE FILE="../../../common_t/vbs_sql_tenposhokuzai.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_reload_layer_TenpoShokuzaiSearch.asp
'*  機能概要	: 食材検索レイヤーの再読込み
'*  	        : M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ = 1(制御有り)の場合に呼び出される食材レイヤ
'*  備考		:
'*  更新履歴	: Rev 22.4.15  新規作成 by 横尾
'************************************************************************

'**************************************************************
'共通定数定義
'**************************************************************

	'【検索条件区分値】
	'--半製品区分
	Const G_CON_HANSEIHIN_KBN_ALL			= 0 '-- 全て
	Const G_CON_HANSEIHIN_KBN_SHOKUZAI		= 1 '-- 食材のみ
	Const G_CON_HANSEIHIN_KBN_HANSEIHIN		= 2 '-- 半製品のみ

	'--発注仕入取扱食材
	Const G_CON_HACCHUU_SHIIRE_SHOKUZAI_TORIATSUKAICHUU = 0 '-- 取扱中
	Const G_CON_HACCHUU_SHIIRE_SHOKUZAI_ALL				= 1 '-- 全て
	Const G_CON_HACCHUU_SHIIRE_SHOKUZAI_SHUURYOU		= 2 '-- 取扱終了
	'-- 食材ｺｰﾄﾞ
	Const G_CON_MEISAI_SYOKUZAI_VALUE 		= 1	'-- 値指定
	Const G_CON_MEISAI_SYOKUZAI_VALUES		= 2	'-- 複数指定
	Const G_CON_MEISAI_SYOKUZAI_FRONTMATCH	= 3	'-- 前方一致
	Const G_CON_MEISAI_SYOKUZAI_FANGE		= 4	'-- 範囲指定


	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xSecond
	Dim xParameterList
	Dim xintResult
	
	'食材検索情報保持配列
	' 列0 : 企業食材CD
	' 列1 : 企業食材名
    ' 列2 : 単価
	Dim xShokuzaiSearchTbl()            '食材情報格納
	Dim xShokuzaiSearchCnt              '食材情報レコード件数
	
	' 【パラメータ格納変数】
    '-- ページング関連変数
	Dim xintPageHoukou			        '初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	Dim xlngRcdNumber			        'レコード位置
	Dim xintMaxCount			        '1ページ最大表示件数
	
	Dim xlngLogonKigyoCd                'ログイン企業CD
	Dim xMotoTenpoIndex                 '振替元店舗CD表示順
	Dim xstrFurikaeMotoBumonCd          '振替元部門CD
    Dim xSakiTenpoIndex                 '振替先店舗CD表示順
	Dim xstrFurikaeSakiBumonCd          '振替先部門CD
    Dim xstrFurikaeMotoTenpoKbn         '振替元店舗区分
    Dim xstrFurikaeMotoTenpoFCKbn       '振替元店舗FC区分
    Dim xstrFurikaeSakiTenpoKbn         '振替先店舗区分
    Dim xstrFurikaeSakiTenpoFCKbn       '振替先店舗FC区分
    Dim xintHaisouFurikaeShokuzaiFlg    '配送部門振替食材制御フラグ
    Dim xlngLogonTenpoCd                'ログイン店舗CD
    Dim xintHaisouBumonCd               '配送部門CD
	
	
	Dim xlngTenpoCd
    Dim xlngMotoTenpoCd
	Dim xlngSakiTenpoCd
    Dim xlngBumonCd

	Dim xstrTenpoNm
	Dim xstrTenpoKbn
	
	'-- 検索条件情報
	Dim xstrFurikaebi                   '振替日
	Dim xintShokuzaiCd_kbn              '-- 食材ｺｰﾄﾞFromの指定区分（1：値指定　2：複数指定　3：前方一致　4：範囲指定）
	Dim xstrShokuzaiCodeFrom            '-- 食材ｺｰﾄﾞ指定（From）
	Dim xstrShokuzaiCodeTo              '-- 食材ｺｰﾄﾞ指定（To）
	Dim xstrShokuzaiNm                  '-- 食材名称
	
	Dim xstrStartUpDateTime

    Dim xObjArgument
    
    Dim xintHanseihinKbn			    '半製品区分
    Dim xintToriatsukaiShokuzaiKbn	    '発注仕入取扱食材区分
    Dim xstrKikaku					    '規格
    Dim xResultCode

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True


    Set objBASP = Server.CreateObject("BASP21")
    Set xParameterList = New ParameterList

    xlngLogonKigyoCd       = cfTryCLng(Trim(Session("wk_ComCd")), 0)    'ログオン企業CD
	'--------------------------------------------------
	' POSTされた値を取得
	'　※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'--------------------------------------------------
    xintPageHoukou               = cfRequestToCLng("intPageHoukou", 0)
    xlngRcdNumber                = cfRequestToCLng("lngRcdNumber", 0)	
    xintMaxCount                 = cfRequestToCLng("intMaxCount", 0)
 
    xMotoTenpoIndex              = cfRequestToCStr("strFurikaeMotoTenpoCd")
    xstrFurikaeMotoBumonCd       = cfRequestToCStr("strFurikaeMotoBumonCd")
    xSakiTenpoIndex              = cfRequestToCStr("strFurikaeSakiTenpoCd")
    xstrFurikaeSakiBumonCd       = cfRequestToCStr("strFurikaeSakiBumonCd")
    xstrFurikaebi                = cfRequestToCStrWithBASP("strFurikaebi", objBASP)
    
    xintShokuzaiCd_kbn           = cfRequestToCLng("shokuzaiCd_kbn", 0)
    xstrShokuzaiCodeFrom         = Trim(CStr(Request("strShokuzaiCode_From")))
    xstrShokuzaiCodeTo           = Trim(CStr(Request("strShokuzaiCode_To")))
    xstrShokuzaiNm               = cfRequestToCStrWithBASP("strshokuzaiNm", objBASP)

    xintHanseihinKbn	         = cfRequestToCLng("strHanseihinKbn", 0)
    xintToriatsukaiShokuzaiKbn   = cfRequestToCLng("strToriatsukaiShokuzaiKbn", 0)
    xstrKikaku			         = cfRequestToCStrWithBASP("strKikaku", objBASP)

    xintHaisouFurikaeShokuzaiFlg = cfRequestToCLng("intHaisouFurikaeShokuzaiFlg", 0)
    xlngLogonTenpoCd             = cfRequestToCLng("lngLogonTenpoCd", 0)

    xstrStartUpDateTime          = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP) '-- アプリケーション起動日時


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
	' DB切断
	'--------------------------------------------------
	cfCloseDatabase

    '--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Select Case xintResult
	Case G_CON_RESULT_CODE_NG		'エラー発生
		Response.Write("err")
		Response.End
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE 'タイムアウト
		Response.Write("timeout")
		Response.End
	Case 0		'検索結果無し
		Response.Write("data_none")
		Response.End
	Case 1	'検索成功
	    Call asCreateHtml_Shokuzai_Search_Header
        Call asCreateHtml_Shokuzai_Search
	End Select

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 22.4.15  新規作成 by 横尾
'************************************************************************
    xintHaisouBumonCd = 0

    '----------------------------------------------
	' 店舗名称取得
	'----------------------------------------------				
	If Not(afGetTenpo(xlngMotoTenpoCd, xstrTenpoNm, xstrTenpoKbn, xMotoTenpoIndex)) Then 
		Exit Sub
	End If

    If Not(afGetTenpo(xlngSakiTenpoCd, xstrTenpoNm, xstrTenpoKbn, xSakiTenpoIndex)) Then 
		Exit Sub
	End If

    '----------------------------------------------
	' 振替元店舗 または 振替先店舗の単価どちらを利用するか判断する
	'----------------------------------------------	       
    afGetTenpoFCKbn xlngMotoTenpoCd,1
    afGetTenpoFCKbn xlngSakiTenpoCd,2

                
    '振替元が店舗単価を利用 ※店舗区分 <> 1(本部) かつ FC区分 = 1(店舗単価を利用する)
    If cint(xstrFurikaeMotoTenpoKbn) <> 1 And cint(xstrFurikaeMotoTenpoFCKbn) = 1 Then
        xlngTenpoCd = xlngMotoTenpoCd
        xlngBumonCd = xstrFurikaeMotoBumonCd
        
    '振替元、振替先共に本部単価を利用 ※店舗区分 = 1(本部) または FC区分 = 0(店舗単価を利用しない)	
    ElseIf (cint(xstrFurikaeMotoTenpoKbn) = 1 Or cint(xstrFurikaeMotoTenpoFCKbn) = 0) And (cint(xstrFurikaeSakiTenpoKbn) = 1 Or cint(xstrFurikaeSakiTenpoFCKbn) = 0) Then
        xlngTenpoCd = xlngMotoTenpoCd
        xlngBumonCd = xstrFurikaeMotoBumonCd       

    Else
        xlngTenpoCd = xlngSakiTenpoCd
        xlngBumonCd = xstrFurikaeSakiBumonCd

    End If


	xSql = ""	
	' SELECT
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "  [SYOKUZAI].[企業食材CD]"
	xSql = xSql & " ,[SYOKUZAI].[企業食材名称]" 
	
    if cint(xstrTenpoKbn)=2 then
        xSql = xSql & " ," & cfGetSqlJissekiTankaTenpoKakaku(xstrFurikaebi,0) & " AS [単価]"
     else
		xSql = xSql & " ," & cfGetSqlJissekiTankaTenpoKakaku(xstrFurikaebi,1) & " AS [単価]"
	end if

	xSql = xSql & " ,CASE WHEN [SYOKUZAI].発注配送部門CD = 0 THEN CASE WHEN [SYOKUZAI].半製品区分=1 THEN [M_振替単位].[単位名称] ELSE [M_単位].[単位名称] END ELSE [M_振替単位].[単位名称] END "
	xSql = xSql & " ,IsNull( WTS_振替伝票MF_食材.行番号,0) 選択済フラグ"
    xSql = xSql & " ,[SYOKUZAI].[発注配送部門CD]"
	xSql = xSql & " ,[SYOKUZAI].[配送区分]" 
    
    ' FROM 
    xSql = xSql & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(xlngLogonKigyoCd,xlngTenpoCd,xObjArgument) & ") AS SYOKUZAI "
	xSql = xSql & " LEFT JOIN M_単位"
	xSql = xSql &   " ON SYOKUZAI.単価単位 = M_単位.単位CD " 
	xSql = xSql & " LEFT JOIN M_単位 AS M_振替単位"
	xSql = xSql &   " ON SYOKUZAI.本部在庫単位 = M_振替単位.単位CD " 

	xSql = xSql & " LEFT JOIN"
	xSql = xSql &      " (SELECT "
	xSql = xSql &        "  CASE WHEN 年月 = dbo.fn_GetGetsudo('" & xstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
	xSql = xSql &        " ,CASE WHEN 年月 = dbo.fn_GetGetsudo('" & xstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
	xSql = xSql &        " ,M_企業.企業CD,店舗CD,部門CD,企業食材CD FROM G_在庫F "
	xSql = xSql & "		  LEFT JOIN M_企業"
	xSql = xSql & "		  ON M_企業.企業CD = G_在庫F.企業CD"
	xSql = xSql &      " WHERE G_在庫F.企業CD = " & xlngLogonKigyoCd & " AND 店舗CD = " & xlngTenpoCd 
	if cfTryCLng(xlngBumonCd,-1)=-1 then
		xSql = xSql &      " AND 部門CD = 0"
	else
		xSql = xSql &      " AND 部門CD = " & xlngBumonCd
	end if
	xSql = xSql & ") as WK"
	xSql = xSql & " ON SYOKUZAI.企業CD =  WK.企業CD "
	xSql = xSql & " AND SYOKUZAI.店舗CD =  WK.店舗CD "
	xSql = xSql & " AND SYOKUZAI.企業食材CD =  WK.企業食材CD "

	xSql = xSql & " LEFT JOIN (SELECT * FROM WTS_振替伝票MF_食材 WHERE SESSIONID = '" & Session.SessionID & "' AND 作成日時 = '" & xstrStartUpDateTime & "') AS  WTS_振替伝票MF_食材"
	xSql = xSql & " ON SYOKUZAI.企業CD = WTS_振替伝票MF_食材.企業CD"
	xSql = xSql & " AND SYOKUZAI.企業食材CD = WTS_振替伝票MF_食材.企業食材CD"

	' WHERE
	xSql = xSql & " WHERE"
	xSql = xSql & " [SYOKUZAI].[企業CD] = " & xlngLogonKigyoCd
	xSql = xSql & " AND [SYOKUZAI].[店舗CD] = " & xlngTenpoCd
	'開始終了は加味しない 2014/4/8
	'xSql = xSql & " AND [SYOKUZAI].[取扱開始日] <= '" & xstrFurikaebi & "'"
	'xSql = xSql & " AND [SYOKUZAI].[取扱終了日] > '" & xstrFurikaebi & "'"
	xSql = xSql & " AND [SYOKUZAI].[開始日] <= '" & xstrFurikaebi & "'"
	xSql = xSql & " AND [SYOKUZAI].[終了日] > '" & xstrFurikaebi & "'"
	xSql = xSql & " AND NOT ("
	xSql = xSql & "      [SYOKUZAI].[ロス管理対象区分] = 0 AND "
	xSql = xSql & "      [SYOKUZAI].[半製品区分] = 1 "
	'xSql = xSql & "      AND ("
	'xSql = xSql & "           [SYOKUZAI].[配送部門CD] <> 0 "
	'xSql = xSql & "           OR  [SYOKUZAI].[配送区分] <> 0 "
	'xSql = xSql & "         )"
	xSql = xSql & "     )"

	'▼▼▼検索条件▼▼▼
	'【半製品】
		Select Case xintHanseihinKbn
		Case G_CON_HANSEIHIN_KBN_SHOKUZAI
			xSql = xSql & "AND [SYOKUZAI].[半製品区分] = 0"
		Case G_CON_HANSEIHIN_KBN_HANSEIHIN
			xSql = xSql & "AND [SYOKUZAI].[半製品区分] = 1"
		End Select
	'【発注仕入取扱食材】
		Select Case xintToriatsukaiShokuzaiKbn
		Case G_CON_HACCHUU_SHIIRE_SHOKUZAI_TORIATSUKAICHUU
			xSql = xSql & "AND [SYOKUZAI].[取扱終了日] >= '" & xstrFurikaebi & "'"
		Case G_CON_HACCHUU_SHIIRE_SHOKUZAI_SHUURYOU
			xSql = xSql & "AND [SYOKUZAI].[取扱終了日] < '" & xstrFurikaebi & "'"
		End Select
	'【取扱終了日】
		xSql = xSql & "AND [SYOKUZAI].[取扱終了日_在庫] >= '" & xstrFurikaebi & "'"
    '【食材ｺｰﾄﾞ】
    '
        Select Case xintShokuzaiCd_kbn
            Case G_CON_MEISAI_SYOKUZAI_VALUE
                If xstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " AND [SYOKUZAI].[企業食材CD] = '" & xstrShokuzaiCodeFrom & "'"
                End If
            Case G_CON_MEISAI_SYOKUZAI_VALUES
                If xstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " AND	[SYOKUZAI].[企業食材CD] IN (" & xstrShokuzaiCodeFrom &")"
                End If
            Case G_CON_MEISAI_SYOKUZAI_FRONTMATCH
                xSql = xSql & " AND	[SYOKUZAI].[企業食材CD] LIKE '" & xstrShokuzaiCodeFrom &"%'"
            Case G_CON_MEISAI_SYOKUZAI_FANGE
                If xstrShokuzaiCodeFrom <> "" then
                    xSql = xSql & " AND	[SYOKUZAI].[企業食材CD] >= '" & xstrShokuzaiCodeFrom & "'"
                end If
                If xstrShokuzaiCodeTo <> "" then
                    xSql = xSql & " AND	[SYOKUZAI].[企業食材CD] <= '" & xstrShokuzaiCodeTo & "'"
                end If
        End Select
    'End If
    
    ' 【食材名称】
    If xstrShokuzaiNm <> "" Then
        xSql = xSql & " AND ([SYOKUZAI].[企業食材名称] LIKE '%" & xstrShokuzaiNm & "%'"
        xSql = xSql & " OR [SYOKUZAI].[企業食材ｶﾅ名称] LIKE '%" & xstrShokuzaiNm & "%')"
    End If
    ' 【規格】
	If xstrKikaku <> "" Then
		xSql = xSql & " AND [SYOKUZAI].[規格] LIKE '%" & xstrKikaku & "%'"
	End If
    ' 【配送部門ログオン時の食材絞り込み】
    '配送部門振替食材制御フラグが1(使用する)の場合
    If xintHaisouFurikaeShokuzaiFlg = "1" Then
        xSql = xSql & " AND (   [SYOKUZAI].[配送区分] = 1"
        xSql = xSql & "      OR [SYOKUZAI].[発注配送部門CD] = " & xlngLogonTenpoCd & ")"
    End If

    '▲▲▲検索条件▲▲▲
    
    ' ORDER BY
    xSql = xSql & " ORDER BY [SYOKUZAI].[企業食材CD]"

	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,xintPageHoukou, xintMaxCount,xlngRcdNumber, xShokuzaiSearchCnt, xShokuzaiSearchTbl,"Syokuzai_Itiran(ajax_reload_layer_SyokuzaiSearch.asp)", "layer_shokuzai", False)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		xintResult = 1
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afCreateSQL(meisai_ajax_search.asp):SQL_DATA_NONE", xSql, xParameterList)
		xintResult = 0
    Case Else
        'SQL_NG
		xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    afSetHaisouShokuzaiTanka

End Sub

   
    
Sub asCreateHtml_Shokuzai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Shokuzai_Search()
'*  機能概要    : 明細部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 22.4.15  新規作成 by 横尾
'************************************************************************
%>
<table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="20%">
        <col width="60%">
        <col width="20%">
    </colgroup>
        <tr>
            <td class="cell_header cell_left" nowrap>食材コード</td>
            <td class="cell_header cell_left" nowrap>食材名称</td>
            <td class="cell_header cell_center" nowrap>選択</td>
        </tr>
        <%For xIdx = 0 To UBound(xShokuzaiSearchTbl,2)%>
        <tr>
            <%' 【食材ｺｰﾄﾞ】 %>
            <td class="cell_field" id="idShokuzaiSearch_ShokuzaiCd_<%= xIdx %>" name="<%= xIdx %>"><% = xShokuzaiSearchTbl(0, xIdx) %></td>
            <%' 【食材名称】 %>
            <td class="cell_field" id="idShokuzaiSearch_ShokuzaiNm_<%= xIdx %>" name="<%= xIdx %>"><% = xShokuzaiSearchTbl(1, xIdx) %></td>
            <%' 【追加ボタン】%>
            <% if cstr(xShokuzaiSearchTbl(4, xIdx))="0" then %>
            <td class="cell_field" id="idShokuzaiSearch_ShokuzaiSentaku_<% = xIdx %>" name="<%= xIdx %>"><img src="<%= G_CON_IMG_BTN_SUB_ADDTION %>" name="ShokuzaiSentaku" alt="食材追加" class="img_button img_center ShokuzaiSentaku" style="margin-top:5px;" id="idShokuzaiSesrch_ShokuzaiSentaku_<% = xIdx %>"/></td>
            <% else %> 
            <td class="cell_field" id="idShokuzaiSearch_ShokuzaiSentaku_<% = xIdx %>" name="<%= xIdx %>"><img src="<%= G_CON_IMG_BTN_SUB_NOADDTION %>" name="<%= xIdx %>" alt="食材追加済" class="img_button img_center" style="margin-top:5px;"/></td>
            <% end if %> 
            <%' 【食材単価（非表示）】 %>
            <input type="hidden" id="idShokuzaiSearch_ShokuzaiTani_<% = xIdx %>" name="<%= xIdx %>" value="<% = xShokuzaiSearchTbl(3, xIdx) %>" />
            <input type="hidden" id="idShokuzaiSearch_ShokuzaiTanka_<% = xIdx %>" name="<%= xIdx %>" value="<% = xShokuzaiSearchTbl(2, xIdx) %>" />
        </tr>
        <% Next %>
</table>
<%
End Sub
 %>

<%
Sub asCreateHtml_Shokuzai_Search_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Shokuzai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 22.4.15  新規作成 by 横尾
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル

	'--- 現在ページ
	xPage = xlngRcdNumber/xintMaxCount + 1
	'--- 総ページ数
	xPageMax = (clng(xShokuzaiSearchCnt) + clng(xintMaxCount) - 1) \ clng(xintMaxCount)
	'xPageMax = 5
	If xPage > 1 Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xPage < xPageMax Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If

%>
	<div id="divPageButtons">

		<table style="width:100%;">
		<colgroup>
			<col />
			<col width="30%">
		</colgroup>
		<tr>
			<td class="cell_center">
				<table>
				<col width="10%">
				<col width="10%">
				<col />
				<col width="10%">
				<col width="10%">
				<tr>
					<td class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="asPageMove(this);" />
					</td class="cell_center">
					<td>
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
							onclick="asPageMove(this);" />
					</td>
					<td class="cell_center" nowrap>
						<select id="selPage" class="selNum3" onchange="asPageMove(this);">
						<%
						For xIdx = 1 To xPageMax
						%>	
							<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
						<%
						Next
						%>
						</select>
						/ <%=xPageMax%>ページ&nbsp;&nbsp;（<%=xShokuzaiSearchCnt%>件）
					</td>
					<td class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
							onclick="asPageMove(this);" />
					</td>
					<td class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
							onclick="asPageMove(this);" />
					</td>			
				</tr>
				</table>
			</td>
		</tr>
		</table>

		<%'ページ遷移用hidden項目 %>
		<input type="hidden" id="hidPageMax"			value="<%= xPageMax %>">

		<input type="hidden" id="hidMaxCount"      value="<% = xintMaxCount %>" />
	    <input type="hidden" id="hidRcdNumber"     value="<% = xlngRcdNumber %>" />

	    <input type="hidden" id="hidHanseihinKbn"                 value="<% = xintHanseihinKbn %>" />
	    <input type="hidden" id="hidToriatsukaiShokuzaiKbn"       value="<% = xintToriatsukaiShokuzaiKbn %>" />
	    <input type="hidden" id="hidKikaku"                       value="<% = xstrKikaku %>" />
	    <input type="hidden" id="hidHaisouFurikaeShokuzaiFlg"     value="<% = xintHaisouFurikaeShokuzaiFlg %>" />
	    <input type="hidden" id="hidLogonTenpoCd"                 value="<% = xlngLogonTenpoCd %>" />
	</div>
<%
End Sub
%>

<%

Function afGetTenpo(ByRef rTenpoCd, ByRef rTenpoNm, ByRef rTenpoKbn, ByVal rTenpoIndex)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗名称を取得
'*  引数        : ByRef rTenpoCd  : 選択店舗CD(OUT)
'*		        : ByRef rTenpoNm  : 選択店舗名称(OUT)
'*		        : ByRef rTenpoIndex  : 選択店舗表示順(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 22.4.15  新規作成 by 横尾
'************************************************************************
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------

	Dim xintFcMode
	Dim xstrLogonUserId
	Dim xstrKitenDay
	Dim xintTenpoKbn
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()	
    Dim xResultCode

	xintFcMode	= G_CON_FC_MODE_NORMAL
	xlngLogonKigyoCd = cfTryCLng(Trim(Session("wk_ComCd")), 0)
	xstrLogonUserId = Trim(Session("LogonId"))
	xintTenpoKbn = G_CON_TENPO_KBN_ALL
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " ,[店舗区分]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintFcMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrKitenDay, "0", rTenpoIndex, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(default_vbs.asp)", "layer_shokuzai", False)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		rTenpoCd	= xTempTbl(0,0)
		rTenpoNm	= xTempTbl(1,0)
		rTenpoKbn	= xTempTbl(2,0)
		
		afGetTenpo = True
    Case SQL_DATA_NONE
        xintResult = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function


 %>
 
<%

Function afGetTenpoFCKbn(ByVal xTenpoCd, ByVal xMotoSaki)
'************************************************************************
'*  関数名      : Function afGetTenpoFCKbn
'*  機能概要    : 振替元・振替先の店舗の店舗区分、FC区分(店舗単価の使用有無)を取得
'*  引数        : ByVal xTenpoCd  :  店舗CD
'*		        : ByVal xMotoSaki :  1：振替元、2：振替先
'*  戻り値      : 
'*  備考        :
'*  更新履歴	: Rev 22.4.7 新規作成 by 横尾
'************************************************************************
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------

    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	Set xParameterList = New ParameterList
	
    xSql = "SELECT "
	xSql = xSql & " [M_店舗].[店舗区分],[M_店舗].[FC区分],[M_配送店舗設定].[配送部門CD]"
	xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_配送店舗設定] WITH(NOLOCK)"
    xSql = xSql & " ON [M_配送店舗設定].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_配送店舗設定].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0) '企業CD
    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
   Call xParameterList.AddNumeric(xTenpoCd, 4, 0)          '店舗CD


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoFCKbn(ajax_reload_layer_ShokuzaiSearch.asp)", "layer_shokuzai", False)
    Select Case xResultCode
    Case SQL_SUCCESS
                
        If xMotoSaki=1 Then

            xstrFurikaeMotoTenpoKbn = xTempTbl(0,0) 
            xstrFurikaeMotoTenpoFCKbn = xTempTbl(1,0)
            
            '振替元が本部単価を利用 配送部門CDを取得
            If cint(xstrFurikaeMotoTenpoKbn) = 1 Then  

                If ISNULL(xTempTbl(2,0)) = true Then
                    xintHaisouBumonCd = 0
                Else
                    xintHaisouBumonCd = cint(xTempTbl(2,0))
                End if 
            End if
            
        Else
    	    xstrFurikaeSakiTenpoKbn = xTempTbl(0,0) 
            xstrFurikaeSakiTenpoFCKbn = xTempTbl(1,0)  
        End If

    Case SQL_DATA_NONE
	    Call csOutputSqlLogError_Param("afGetTenpoFCKbn(ajax_reload_layer_ShokuzaiSearch.asp):SQL_DATA_NONE", xSql, xParameterList)
        xintResult = G_CON_RESULT_CODE_NG
        Set xParameterList = New ParameterList
        Exit Function
    Case Else
        'SQL_NG
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = New ParameterList
        Exit Function
    End Select

	Set xParameterList = Nothing
    
End Function

 %>

<%
Function afSetHaisouShokuzaiTanka()
'************************************************************************
'*  関数名　　: function afSetHaisouShokuzaiTanka() 
'*  版数　　　: 001
'*  機能概要　: 振替元が本部単価を利用　かつ　配送区分設定ありの食材の単価を配送店舗単価に設定
'*  引数　　　: なし
'*  戻り値    : なし
'*  備考　　　:
'*  更新履歴　: Rev 22.4.27 新規作成 by 横尾
'************************************************************************
    Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim xObjArgument
    Dim xIdx

    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True

    For xIdx = 0 To UBound(xShokuzaiSearchTbl,2)

        '振替元が本部単価を利用　かつ　配送区分設定あり ※店舗区分 = 1(本部) かつ 配送部門CD != 0
        If (cint(xstrFurikaeMotoTenpoKbn) = 1 And Not(xintHaisouBumonCd = 0)) Then                
            If Not(cint(xShokuzaiSearchTbl(5,xIdx)) = 0) And Not(cint(xShokuzaiSearchTbl(6,xIdx)) = 0) then
	
                xSql = "SELECT"
                if cint(xstrTenpoKbn)=2 then
                    xSql = xSql & cfGetSqlJissekiTankaTenpoKakaku(xstrFurikaebi,0) & " AS [単価]"
                 else
		            xSql = xSql & cfGetSqlJissekiTankaTenpoKakaku(xstrFurikaebi,1) & " AS [単価]"
	            end if   
                xSql = xSql & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(xlngLogonKigyoCd,xintHaisouBumonCd,xObjArgument) & ") AS SYOKUZAI "
	            xSql = xSql & " LEFT JOIN M_単位"
	            xSql = xSql &   " ON SYOKUZAI.単価単位 = M_単位.単位CD " 
	            xSql = xSql & " LEFT JOIN M_単位 AS M_振替単位"
	            xSql = xSql &   " ON SYOKUZAI.本部在庫単位 = M_振替単位.単位CD " 

	            xSql = xSql & " LEFT JOIN"
	            xSql = xSql &      " (SELECT "
	            xSql = xSql &        "  CASE WHEN 年月 = dbo.fn_GetGetsudo('" & xstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
	            xSql = xSql &        " ,CASE WHEN 年月 = dbo.fn_GetGetsudo('" & xstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
	            xSql = xSql &        " ,M_企業.企業CD,店舗CD,部門CD,企業食材CD FROM G_在庫F "
	            xSql = xSql & "		  LEFT JOIN M_企業"
	            xSql = xSql & "		  ON M_企業.企業CD = G_在庫F.企業CD"
	            xSql = xSql &      " WHERE G_在庫F.企業CD = " & xlngLogonKigyoCd & " AND 店舗CD = " & xintHaisouBumonCd 
	            if cfTryCLng(xlngBumonCd,-1)=-1 then
		            xSql = xSql &      " AND 部門CD = 0"
	            else
		            xSql = xSql &      " AND 部門CD = " & xlngBumonCd
	            end if
	            xSql = xSql & ") as WK"
	            xSql = xSql & " ON SYOKUZAI.企業CD =  WK.企業CD "
	            xSql = xSql & " AND SYOKUZAI.店舗CD =  WK.店舗CD "
	            xSql = xSql & " AND SYOKUZAI.企業食材CD =  WK.企業食材CD "

	            xSql = xSql & " LEFT JOIN (SELECT * FROM WTS_振替伝票MF_食材 WHERE SESSIONID = '" & Session.SessionID & "' AND 作成日時 = '" & xstrStartUpDateTime & "') AS  WTS_振替伝票MF_食材"
	            xSql = xSql & " ON SYOKUZAI.企業CD = WTS_振替伝票MF_食材.企業CD"
	            xSql = xSql & " AND SYOKUZAI.企業食材CD = WTS_振替伝票MF_食材.企業食材CD"

	            ' WHERE
	            xSql = xSql & " WHERE"
	            xSql = xSql & " [SYOKUZAI].[企業CD] = " & xlngLogonKigyoCd
                xSql = xSql & " AND [SYOKUZAI].[企業食材CD] = '" & xShokuzaiSearchTbl(0,xIdx) & "'"
	            xSql = xSql & " AND [SYOKUZAI].[店舗CD] = " & xintHaisouBumonCd
	            xSql = xSql & " AND [SYOKUZAI].[開始日] <= '" & xstrFurikaebi & "'"
	            xSql = xSql & " AND [SYOKUZAI].[終了日] > '" & xstrFurikaebi & "'"
	            xSql = xSql & " AND NOT ("
	            xSql = xSql & "      [SYOKUZAI].[ロス管理対象区分] = 0 AND "
	            xSql = xSql & "      [SYOKUZAI].[半製品区分] = 1 "
	            xSql = xSql & "     )"

                xResultCode = cfMkArraySearchData(xSql,xTempCnt,xTempTbl,false)
                Select Case xResultCode
                Case SQL_SUCCESS

                        xShokuzaiSearchTbl(2,xIdx) = xTempTbl(0,0)

                Case SQL_DATA_NONE
	                 call asErrorHTML(4)
                    Exit Function
                Case Else
                    'SQL_NG
                    call csOutputLogTxt(err.number, "afGetSTenpo(meisai_SeigyoFlag_On.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
                    call asErrorHTML(99)
                    Exit Function
                End Select
	    
            End If
        End If
    next

End Function
%>

