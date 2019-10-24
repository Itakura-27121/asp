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
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../defaultConnection.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuBunruiGyotaiSelect_ajax.asp
'*  機能概要        : 業態発注分類セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 14.4.9   「(ID名)_ValueType」に値2を追加 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		'セレクトボックスのID
	Dim xintMode			'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	'ログオン企業CD
	Dim xstrLogonUserId		'ログオンユーザID
	Dim xintTenpoKubun		'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		'基点日
	Dim xlngSelKigyoCd		'選択企業CD(選択無し時0)
	Dim xstrSelGyotai		'選択業態(選択無し時"0")
	Dim xintGyotaiValueType	'選択業態の値の持ち方
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(業態)が選択無しの場合選択無しのみ)
	Dim xintValueType		'値の持ち方（0:発注分類CD、2:発注分類CD、その他:エラー）
	Dim xblnDebugMode		'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	
	Dim xxKizyunbi
    Dim xxAfter
    Dim xxNow
    Dim xxBefore
    Dim xxOr
    Dim xxHacchu
    Dim xxZaiko
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelGyotai				= cfRequestToCStr("strSelGyotai")
	xintGyotaiValueType			= cfRequestToCInt("intGyotaiValueType", G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	xxKizyunbi  = cfRequestToCStr("strKizyunbi")
    xxAfter     = cfRequestToCStr("strAfter")
    xxNow       = cfRequestToCStr("strNow")
    xxBefore    = cfRequestToCStr("strBefore")
    xxOr        = cfRequestToCStr("strOr")
    xxHacchu    = cfRequestToCStr("strHacchu")
    xxZaiko     = cfRequestToCStr("strZaiko")
    
	'--------------------------------------------------------
	' 表示業態発注分類リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xstrSelGyotai = "0" Then
		'選択無しのみ
		xDataListCnt = 0
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunruiGyotaiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		xSql = "SELECT DISTINCT"
		xSql = xSql & " [発注分類CD]"
		xSql = xSql & ",[発注分類名称]"
		xSql = xSql & " FROM [M_業態発注分類]"
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_業態発注分類].[企業CD]"
		xSql = xSql & ")"
		If (CInt(xintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
			'店舗ユーザ
			xSql = xSql & " AND EXISTS"
			xSql = xSql & "(SELECT * FROM [M_店舗]"
			xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
			xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
			xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
			xSql = xSql & ")"
			Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
			Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
		End If
		If xstrSelGyotai <> "0" Then
			Select Case xintGyotaiValueType
			Case G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE
				xSql = xSql & " AND [業態CD] = ?"
				Call xParameterList.AddNumeric(CInt(xstrSelGyotai), 4, 0)	'業態CD…Numeric(4, 0)
			Case G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI
				xSql = xSql & " AND [企業CD] = ?"
				Call xParameterList.AddNumeric(CLng(Left(xstrSelGyotai, 8)), 8, 0)	'企業CD…Numeric(8, 0)
				xSql = xSql & " AND [業態CD] = ?"
				Call xParameterList.AddNumeric(CInt(Mid(xstrSelGyotai, 9)), 4, 0)	'業態CD…Numeric(4, 0)
			End Select
		End If
	
	    '◆基準日が入力済みの場合
	    If Left(xxKizyunbi,4) <> "9999" Then
    	    
            '使用終了選択時
            If xxAfter <> "true" Then
                xSql = xSql & " AND 使用終了日 >= ?"
                Call xParameterList.AddVarchar(xxKizyunbi,10)   '基準日…Varchar(10)            
            End If
            
            '--使用中選択時
            If xxNow <> "true" Then
                xSql = xSql & " AND ( "
                xSql = xSql & "使用終了日 < ?"
                Call xParameterList.AddVarchar(xxKizyunbi,10)   '基準日…Varchar(10)
                xSql = xSql & " OR 使用開始日 > ? )"
                Call xParameterList.AddVarchar(xxKizyunbi,10)   '基準日…Varchar(10)            
            End If
            
            '--使用開始前選択時
            If xxBefore <> "true" Then
                xSql = xSql & " AND 使用開始日 <= ? "
                Call xParameterList.AddVarchar(xxKizyunbi,10)   '基準日…Varchar(10)
            End If        
        End If
        
        '◆使用業務区分が入力済みの場合
        If xxOr = "true" OR xxHacchu = "true" OR xxZaiko = "true" Then
            xSql = xSql & " AND( " 
            
            If xxOr = "true" Then
                xSql = xSql & "使用区分 = 0 "
                If xxHacchu = "true" OR xxZaiko = "true" Then
                    xSql = xSql & "OR "
                End If
            End If
            
            If xxHacchu = "true" Then
                xSql = xSql & "使用区分 = 1 "
                If xxZaiko = "true" Then
                    xSql = xSql & "OR "
                End If
            End If
            
            If xxZaiko = "true" Then
                xSql = xSql & "使用区分 = 2 "
            End If
            
            xSql = xSql & " ) " 
        End If       
    
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [発注分類CD]"
		xSql = xSql & ",[発注分類名称]"
		
		'SQL実行
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuBunruiGyotaiSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
			Set xParameterList = Nothing
			Call cfCloseDatabase
			Response.End()
		End If
		Set xParameterList = Nothing
		'DB接続解除
		Call cfCloseDatabase
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintFlgNoSelect > 0 Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = "選択無し"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE_TEXT_TYPE_2
				xValue = xDataListTbl(0, xIdx)
				xText  = "(業態)[" & xDataListTbl(0, xIdx) & "]" & xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
