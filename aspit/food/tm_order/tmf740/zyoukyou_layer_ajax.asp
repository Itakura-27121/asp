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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->

<!--#INCLUDE FILE="../tmf740/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf740/zyoukyou_layer_js.asp"-->

<!--#INCLUDE FILE="../tmf740/GyotaiTenpoHacchu/HacchuBunrui_tmf740_Select_js.asp"-->
<!--#INCLUDE FILE="../tmf740/GyotaiHacchu/HacchuBunruiGyotaiSelect_js.asp"-->

<%
'************************************************************************
'*  ファイル名  : zyoukyou_layer_ajax.asp
'*  機能概要    : 登録状況ダウンロードのレイヤー表示Ajax処理
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
    Dim apintGyotaiCd
    Dim apstrTenpoCd
    Dim apstrHacchuCd
    Dim apstrDLFileName
    Dim objBASP
    Dim xHide
    Dim apHacchuGyotaiFlg   '本部ログイン時の業態発注分類存在ﾌﾗｸﾞ(0:なし 1:あり）
    Dim apHacchuTenpoFlg    '本部ログイン時の店舗発注分類存在ﾌﾗｸﾞ(0:なし 1:あり）
    Dim apstrDisableGyotai
    Dim apstrDisableTenpo
    
    'リストの中身をカンマ区切りで作成
    Dim apstrGyotaiHacchuCd
    Dim apstrGyotaiTenpoHacchuCd   
    
    Dim apKizyunbi
    Dim apAfter
    Dim apNow
    Dim apBefore
    Dim apOr
    Dim apHacchu
    Dim apZaiko
    
    apHacchuGyotaiFlg = 1
    apHacchuTenpoFlg  = 1
    apstrDisableGyotai = ""
    apstrDisableTenpo = ""
    
	'■変数宣言 	   
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName    = cfRequestToCStr("strLogName")
	apstrKitenDay   = cfRequestToCStr("strKitenDay")
	apintGyotaiCd   = cfRequestToCInt("intGyotaiCd",0)
	apstrTenpoCd    = cfRequestToCStr("strTenpoCd")
	apstrHacchuCd   = cfRequestToCStr("strHacchuCd")
    apstrDLFileName = cfRequestToCStrWithBASP("strDLFileName",objBASP)
    
    apKizyunbi      = cfRequestToCStr("strKizyunbi")
    apAfter         = cfRequestToCStr("strAfter")
    apNow           = cfRequestToCStr("strNow")
    apBefore        = cfRequestToCStr("strBefore")
    apOr            = cfRequestToCStr("strOr")
    apHacchu        = cfRequestToCStr("strHacchu")
    apZaiko         = cfRequestToCStr("strZaiko")
    
	Set objBASP = Nothing
	
	'クッキー値取得
	If apstrComType <> CON_TENPO Then
	    apintC_UnitZ  = csLoadCookieInt("C_rdoUnitZ", P_CON_UNIT_DEFAULT)          ' 表示対象
	End If
	
    apintC_rdoNoneZ   = csLoadCookieInt("C_rdoNoneZ", P_CON_NONE_DEFAULT)          ' 未設定食材
    apintC_rdoAssyuku = csLoadCookieInt("C_rdoAssyuku", P_CON_ASSYUKU_DEFAULT)     ' 圧縮形式
    
	'セッションチェック
	If Not(cfSessionCheck_t) Then Response.End
	
	'DB接続
	If Not cfConnectDatabase Then Response.End
		
	'--------------------------------------------------
	' 存在チェック
	'--------------------------------------------------
	If Not afExistCheck() Then
	    Response.Clear()
	    Call asCreateHtml_Err	    
	    Call cfCloseDatabase
	    Response.End
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Call asCreateHtml_Zyoukyou_layer()	
	
	'【レイヤー・セレクト・検索用インクルードの読込】
    '◆ログインユーザーが「店舗」以外の場合
    'If apstrComType <> CON_TENPO Then
	    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector_Z", apblnConst_DebugMode)    '店舗セレクト	    
        Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)                   '店舗検索レイヤー        
        Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector_Z", apblnConst_DebugMode)  '業態セレクト
    'End If    
    Call asIncludeHacchuBunrui_tmf740_SelectHeader_Param("idHacchuBunruiSelector", apblnConst_DebugMode)    '発注分類セレクト（業態/店舗）
    Call asIncludeHacchuBunruiGyotaiSelectHeader_Param("idHacchuBunruiGyotaiSelector", apblnConst_DebugMode)  '発注分類セレクト（業態）
    
%>

<%
Function afExistCheck()
'************************************************************************
'*  関数名      : Function afExistCheck
'*  機能概要    : 各セレクトの存在チェックを行う
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
    afExistCheck = false
    
    '業態リストの存在チェック
    If Not cfIsExistGyotaiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
        apintDefault_ErrCd = P_CON_ERROR_GYOTAI
        Exit Function
    End If
	
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
        apintDefault_ErrCd = P_CON_ERROR_TENPO
        Exit Function
    End If
    
    '業態発注分類リストの存在チェック（店舗ログイン時以外）
    If apstrComType <> CON_TENPO Then
        '発注分類リスト（業態）の存在チェック AND '発注分類リスト（店舗）の存在チェック
        If Not afIsExistHacchuBunruiGyotaiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) _
            AND Not afIsExistHacchuBunruiTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
            apintDefault_ErrCd = P_CON_ERROR_HACCHU
            Exit Function
        End If
        
        '----------判定用----------------------
        '発注分類リスト（業態）の存在チェック 
        If Not afIsExistHacchuBunruiGyotaiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
            apHacchuGyotaiFlg = 0
        End If
        
        '発注分類リスト（店舗）の存在チェック 
        If Not afIsExistHacchuBunruiTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
            apHacchuTenpoFlg = 0
        End If
        
        If apHacchuGyotaiFlg = 0 Then
            apintC_UnitZ = 2
            apstrDisableGyotai = "disabled = disabled"
        End If
        
        If apHacchuTenpoFlg = 0 Then
            apintC_UnitZ = 1
            apstrDisableTenpo = "disabled = disabled"
        End If  
        '--------------------------------------
        
    Else
        '発注分類リスト（業態）の存在チェック AND '発注分類リスト（店舗）の存在チェック
        If Not afIsExistHacchuBunruiGyotaiList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) _
            AND Not afIsExistHacchuBunruiTenpoList_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
            apintDefault_ErrCd = P_CON_ERROR_HACCHU
            Exit Function
        End If
    End If
       
    afExistCheck = true
End Function
%>

<%
Function afIsExistHacchuBunruiGyotaiList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistHacchuBunruiGyotaiList_Param
'*  機能概要    : 業態発注分類リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogonGyotai        : ログオン店舗の業態で絞り込む場合True(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afIsExistHacchuBunruiGyotaiList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業態発注分類]"
	xSql = xSql & " WHERE EXISTS"
	If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
		'店舗ユーザ		
		xSql = xSql & "(SELECT * FROM [M_店舗]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態発注分類].[企業CD]"
		xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
		xSql = xSql & " AND [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
	Else		
		xSql = xSql & "(SELECT * FROM [M_店舗]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態発注分類].[企業CD]"
		xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
		xSql = xSql & ")"
	End If
	
	'◆基準日が入力済みの場合
    If Left(apKizyunbi,4) <> "9999" Then
	    
        '使用終了選択時
        If apAfter <> "true" Then
            xSql = xSql & " AND 使用終了日 >= ?"
            Call xParameterList.AddVarchar(apKizyunbi,10)   '基準日…Varchar(10)            
        End If
        
        '--使用中選択時
        If apNow <> "true" Then
            xSql = xSql & " AND ( "
            xSql = xSql & "使用終了日 < ?"
            Call xParameterList.AddVarchar(apKizyunbi,10)   '基準日…Varchar(10)
            xSql = xSql & " OR 使用開始日 > ? )"
            Call xParameterList.AddVarchar(apKizyunbi,10)   '基準日…Varchar(10)            
        End If
        
        '--使用開始前選択時
        If apBefore <> "true" Then
            xSql = xSql & " AND 使用開始日 <= ? "
            Call xParameterList.AddVarchar(apKizyunbi,10)   '基準日…Varchar(10)
        End If        
    End If
    
    '◆使用業務区分が入力済みの場合
    If apOr = "true" OR apHacchu = "true" OR apZaiko = "true" Then
        xSql = xSql & " AND( " 
        
        If apOr = "true" Then
            xSql = xSql & "使用区分 = 0 "
            If apHacchu = "true" OR apZaiko = "true" Then
                xSql = xSql & "OR "
            End If
        End If
        
        If apHacchu = "true" Then
            xSql = xSql & "使用区分 = 1 "
            If apZaiko = "true" Then
                xSql = xSql & "OR "
            End If
        End If
        
        If apZaiko = "true" Then
            xSql = xSql & "使用区分 = 2 "
        End If
        
        xSql = xSql & " ) " 
    End If       
    
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "afIsExistHacchuBunruiGyotaiList_Param(HacchuBunruiGyotaiSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		afIsExistHacchuBunruiGyotaiList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>

<%
Function afIsExistHacchuBunruiTenpoList_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKubun, ByVal vstrKitenDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function afIsExistHacchuBunruiTenpoList_Param
'*  機能概要    : 店舗発注分類リストデータの存在チェック
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKubun         : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afIsExistHacchuBunruiTenpoList_Param = False
	
	Set xParameterList = New ParameterList
	xSql = "SELECT TOP 1"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_発注分類]"
	xSql = xSql & " WHERE "
	If CInt(vintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
		'店舗ユーザ
		xSql = xSql & " [企業CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
	Else
		xSql = xSql & " EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKubun, vstrKitenDay, "0", "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_発注分類].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_発注分類].[店舗CD]"
		xSql = xSql & ")"
	End If
	
	'◆基準日が入力済みの場合
    If Left(apKizyunbi,4) <> "9999" Then
	    
        '使用終了選択時
        If apAfter <> "true" Then
            xSql = xSql & " AND 使用終了日 >= ?"
            Call xParameterList.AddVarchar(apKizyunbi,10)   '基準日…Varchar(10)            
        End If
        
        '--使用中選択時
        If apNow <> "true" Then
            xSql = xSql & " AND ( "
            xSql = xSql & "使用終了日 < ?"
            Call xParameterList.AddVarchar(apKizyunbi,10)   '基準日…Varchar(10)
            xSql = xSql & " OR 使用開始日 > ? )"
            Call xParameterList.AddVarchar(apKizyunbi,10)   '基準日…Varchar(10)            
        End If
        
        '--使用開始前選択時
        If apBefore <> "true" Then
            xSql = xSql & " AND 使用開始日 <= ? "
            Call xParameterList.AddVarchar(apKizyunbi,10)   '基準日…Varchar(10)
        End If        
    End If
    
    '◆使用業務区分が入力済みの場合
    If apOr = "true" OR apHacchu = "true" OR apZaiko = "true" Then
        xSql = xSql & " AND( " 
        
        If apOr = "true" Then
            xSql = xSql & "使用区分 = 0 "
            If apHacchu = "true" OR apZaiko = "true" Then
                xSql = xSql & "OR "
            End If
        End If
        
        If apHacchu = "true" Then
            xSql = xSql & "使用区分 = 1 "
            If apZaiko = "true" Then
                xSql = xSql & "OR "
            End If
        End If
        
        If apZaiko = "true" Then
            xSql = xSql & "使用区分 = 2 "
        End If
        
        xSql = xSql & " ) " 
    End If       
	'SQL実行
	If cfIsExistData_Param(xSql, xParameterList, "afIsExistHacchuBunruiTenpoList_Param(HacchuBunruiTenpoSelect.asp)", "selectbox_param", vblnLogFlg) = SQL_SUCCESS Then
		afIsExistHacchuBunruiTenpoList_Param = True
	End If
	Set xParameterList = Nothing
	
End Function
%>

<%
Sub asCreateHtml_Err()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Err() 
'*  機能概要    : 登録状況DL画面のエラーHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
    <div style="text-align:center; width:560px; padding-top:80px; padding-bottom:80px;">
        <!--#INCLUDE FILE="../tmf740/error.asp"-->
    </div>
    <input type="hidden" id="hiddenErr" value="1"/>
<%
End Sub
%>

<%
Sub asCreateHtml_Zyoukyou_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Zyoukyou_layer() 
'*  機能概要    : 登録状況DL画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>

<form name="frmZyoukyou" action="zyoukyou_layeriframe_Start.asp" method="post">

    <table class="tbl_radius tbl_shadow">
	<colgroup>
	    <col width="110px" />
	    <col width="auto" />	    
	</colgroup>
	
	<!--【表示条件】（店舗ログイン時は非表示）-->	
    <% If apstrComType <> CON_TENPO Then %>
	<tr>
	    <td class="common_search_cell_header" >
	        表示条件
	    </td>	   
	    <td class="cell_field">
		    <input type="radio" name="rdoUnitZ" id="rdoUnitZ_<%=P_CON_UNIT_GYOTAI %>" value="<%=P_CON_UNIT_GYOTAI %>" <%= apstrDisableGyotai %>
		    <% = cfCompareToChecked(apintC_UnitZ, P_CON_UNIT_GYOTAI) %> onchange="asChangeUnitZ();">
	        <label for="rdoUnitZ_<%=P_CON_UNIT_GYOTAI %>" <%= apstrDisableGyotai %>>業態</label>
		    <input type="radio" name="rdoUnitZ" id="rdoUnitZ_<%=P_CON_UNIT_TENPO %>" value="<%=P_CON_UNIT_TENPO %>" <%= apstrDisableTenpo %>
		    <% = cfCompareToChecked(apintC_UnitZ, P_CON_UNIT_TENPO) %> onchange="asChangeUnitZ();">
	        <label for="rdoUnitZ_<%=P_CON_UNIT_TENPO %>" <%= apstrDisableTenpo %>>店舗</label>
	    </td>
    </tr>

    <!--【業態名】-->
    <tr>
        <td class="common_search_cell_header" name="UnitGyotaiZ">
			業態名			
		</td>
		<td class="cell_field" style="padding: 3px; width:400px">
			<select id="idGyotaiSelector_Z" class="sel_100per" name="UnitGyotaiZ">
			</select>
			<input type="hidden" id="idGyotaiSelector_Z_InitValue"          value="<%= apintGyotaiCd %>">
            <input type="hidden" id="idGyotaiSelector_Z_FlagNoSelect"       value="1">
            <input type="hidden" id="idGyotaiSelector_Z_FlagHacchuBunrui"   value="0">      
            <input type="hidden" id="idGyotaiSelector_Z_ValueType" value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
		</td>
	</tr>
	
	<!--【店舗名】-->
    <tr>
        <td class="cell_header_search TenpoSearchAreaOpenerSecond" name="UnitTenpoZ" id="idUnitTenpoZLab" nowrap>
	        店舗名	        
	        <img id="idSearch_Glass" src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector_Z" />
	        <input type="hidden" class="LayerTop" value="" />
	        <input type="hidden" class="LayerLeft" value="350" />
        </td>
	    <td class="cell_field" style="padding: 3px; width:400px" name="UnitTenpoZ" id="idUnitTenpoZSel">
		    <select id="idTenpoSelector_Z" class="sel_100per" size="5" multiple>
		    </select>			        
		    <input type="hidden" id="idTenpoSelector_Z_InitValue"           value="<%= apstrTenpoCd %>">
            <input type="hidden" id="idTenpoSelector_Z_FlagNoSelect"        value="1">
            <input type="hidden" id="idTenpoSelector_Z_FlagTenpoTanka"      value="9">
            <input type="hidden" id="idTenpoSelector_Z_FlagHacchuBunrui"    value="0">	            	                
            <input type="hidden" id="idTenpoSelector_Z_ValueType"           value="<%= G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            <input type="hidden" id="idTenpoSelector_Z_IdGyotaiSelect"      value="idGyotaiSelector_Z">	            	                
	    </td>
	</tr>	
	<% Else %>
	<tr style="display:none">
	    <td>
	    <select id="idGyotaiSelector_Z">
	        <input type="hidden" id="idGyotaiSelector_Z_InitValue"          value="<%= 0 %>">
            <input type="hidden" id="idGyotaiSelector_Z_FlagNoSelect"       value="1">
            <input type="hidden" id="idGyotaiSelector_Z_FlagHacchuBunrui"   value="0">      
            <input type="hidden" id="idGyotaiSelector_Z_ValueType"          value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>" >
		</select>
		</td>
	</tr>
	<tr style="display:none">
	    <td>
	    <select id="idTenpoSelector_Z">
	        <input type="hidden" id="idTenpoSelector_Z_InitValue"           value="<%= aplngLogonTenpoCd %>">
            <input type="hidden" id="idTenpoSelector_Z_FlagNoSelect"        value="1">
            <input type="hidden" id="idTenpoSelector_Z_FlagTenpoTanka"      value="9">
            <input type="hidden" id="idTenpoSelector_Z_FlagHacchuBunrui"    value="0">	            	                
            <input type="hidden" id="idTenpoSelector_Z_ValueType"           value="<%= G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
            <input type="hidden" id="idTenpoSelector_Z_IdGyotaiSelect"      value="idGyotaiSelector_Z">	        
		</select>
		</td>
	</tr>
	<% End If %>
    
    <% If apstrComType = CON_TENPO Then 
	    xHide = "display:none"
	   Else
	    xHide = ""
	   End If %>
	<%'発注分類（表示条件：業態）%>
	<tr id="idGyotaiHacchuBunrui" style=<%=xHide%>>
		<td class="common_search_cell_header">
			発注分類名
		</td>
		<td class="cell_field" style="padding: 3px; width:400px">
			<select id="idHacchuBunruiGyotaiSelector" name="selHacchuBunruiGyotai" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idHacchuBunruiGyotaiSelector_InitValue"     value="<%= apstrHacchuCd %>">
			<input type="hidden" id="idHacchuBunruiGyotaiSelector_FlagNoSelect"  value="1">			
			<input type="hidden" id="idHacchuBunruiGyotaiSelector_IdGyotaiSelect"value="idGyotaiSelector_Z">
			<input type="hidden" id="idHacchuBunruiGyotaiSelector_ValueType" value="<%= G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE_TEXT_TYPE_2 %>">
		</td>
	</tr>
	
	
	<%'発注分類（表示条件：店舗）%>
	<tr id="idHacchuBunrui">
		<td class="common_search_cell_header">
			発注分類名
		</td>
		<td class="cell_field" style="padding: 3px; width:400px">
			<select id="idHacchuBunruiSelector" name="selHacchuBunrui" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idHacchuBunruiSelector_InitValue"     value="<%= apstrHacchuCd %>">
			<input type="hidden" id="idHacchuBunruiSelector_FlagNoSelect"  value="1">			
			<input type="hidden" id="idHacchuBunruiSelector_IdGyotaiSelect"value="idGyotaiSelector_Z">
			<input type="hidden" id="idHacchuBunruiSelector_IdTenpoSelect" value="idTenpoSelector_Z">
			<input type="hidden" id="idHacchuBunruiSelector_FlagKeepSelected" value="0">			
		</td>
	</tr>	
	
    <%'表示データ%>
    <tr>
        <td class="common_search_cell_header">
			未設定食材
		</td>
		<td class="cell_field" style="padding: 3px;">
		    <input type="radio" name="rdoNoneZ" id="rdoNoneZ_<%=P_CON_NONE_NOT %>" value="<%=P_CON_NONE_NOT %>"
		    <% = cfCompareToChecked(apintC_rdoNoneZ, P_CON_NONE_NOT) %> >
		        <label for="rdoNoneZ_<%=P_CON_NONE_NOT %>">含まない</label>
		    <input type="radio" name="rdoNoneZ" id="rdoNoneZ_<%=P_CON_NONE %>" value="<%=P_CON_NONE %>"
		    <% = cfCompareToChecked(apintC_rdoNoneZ, P_CON_NONE) %> >
		        <label for="rdoNoneZ_<%=P_CON_NONE %>">含む</label>
	    </td>
    </tr>
    
    <%'ダウンロードファイル名%>
    <tr>
	    <td class="common_search_cell_header">
			DLファイル名
		</td>
		<td class="cell_field" style="padding: 3px;">
		    <input type="text" id="idDLFileName" name="DLFileName" style="width:395px" maxlength="30" value="<%= apstrDLFileName %>">
		</td>
	</tr>
 
    <%'圧縮形式%>
    <tr>
        <td class="common_search_cell_header">
			圧縮形式
		</td>
		<td class="cell_field" style="padding: 3px;">
		    <input type="radio" name="rdoAssyuku" id="rdoAssyuku_<%=P_CON_ASSYUKU_CAB %>" value="<%=P_CON_ASSYUKU_CAB %>"
		    <% = cfCompareToChecked(apintC_rdoAssyuku, P_CON_ASSYUKU_CAB) %> >
		        <label for="rdoAssyuku_<%=P_CON_ASSYUKU_CAB %>">CAB形式</label>
		    <input type="radio" name="rdoAssyuku" id="rdoAssyuku_<%=P_CON_ASSYUKU_NONE %>" value="<%=P_CON_ASSYUKU_NONE %>"
		    <% = cfCompareToChecked(apintC_rdoAssyuku, P_CON_ASSYUKU_NONE) %> >
		        <label for="rdoAssyuku_<%=P_CON_ASSYUKU_NONE %>">非圧縮</label>
	    </td>
    </tr>        
	
    <%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
    <input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />    
    <input type="hidden" id="idSelect_Common_MstReferType"			name="Common_MstReferType"				value="<%= apintMstReferType %>">    
    <input type="hidden" id="idSelect_Common_LogonShiiresakiCd"		name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonKigyoCd %>">
    <input type="hidden" id="hiddenErr" value="0"/> 
    
    <!--発注分類セレクト用、引継値-->
    <input type="hidden" id="idSelect_Common_Kizyunbi"  name="Select_Common_Kizyunbi"   value="<%= apKizyunbi %>">  <!--基準日-->
    <input type="hidden" id="idSelect_Common_After"     name="Select_Common_After"      value="<%= apAfter %>">     <!--使用終了ﾌﾗｸﾞ-->
    <input type="hidden" id="idSelect_Common_Now"       name="Select_Common_Now"        value="<%= apNow %>">       <!--使用中ﾌﾗｸﾞ-->
    <input type="hidden" id="idSelect_Common_Before"    name="Select_Common_Before"     value="<%= apBefore %>">    <!--使用開始前ﾌﾗｸﾞ-->
    <input type="hidden" id="idSelect_Common_Or"        name="Select_Common_Or"         value="<%= apOr %>">        <!--在庫・発注で使用-->
    <input type="hidden" id="idSelect_Common_Hacchu"    name="Select_Common_Hacchu"     value="<%= apHacchu %>">    <!--発注でのみ使用-->
    <input type="hidden" id="idSelect_Common_Zaiko"     name="Select_Common_Zaiko"      value="<%= apZaiko %>">     <!--在庫でのみ使用-->
    <!------------------------------->        
</form>

<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
<table>
<td width="500px">
<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgResetZ" alt="入力リセット" class="img_right img_button" style="margin-top:10px">
<img src="<% = G_CON_IMG_BTN_SUB_DOWNLOAD %>" name="imgDownloadZ" alt="ダウンロード" class="img_right img_button" style="margin-top:10px; margin-right:20px">
</td>
</table>

<%
End Sub
%>
