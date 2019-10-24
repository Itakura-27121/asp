<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgr240/const.asp"-->
<!--#INCLUDE FILE="../tgr240/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgr240/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : kigyochange_ajax.asp
'*  機能概要    : 企業変更時の棚卸日取得のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'***********************************************************************
	
	'共用変数初期化
	apblnTheoreticalValueFlg = False
	apstrZaikoShimeYM_third = ""
	apstrZaikoShimeYM_third_F = ""
	apstrZaikoShimeYM_CheckMsg = ""
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
	aplngSelKigyo               = apRequestDataMap.GetLng("idKigyoSelector",0)
	
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_KigyoChange()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		Call asCreateHtml_TaishoKikan()
	Else
		Response.Clear()
		Call asCreateHtml_KigyoChange_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_KigyoChange()
'************************************************************************
'*  関数名      : Sub asMain_KigyoChange()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************   
    
    '決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '前回棚卸日・今回棚卸日の初期値を取得
	Call asGetInitialTanaoroshiDate(apstrKitenDay, apdatePrevTanaoroshiDate, apdateThisTanaoroshiDate, apstrTaishoMonth)
	
	'部門の存在チェック
	If Not afCheckBumonExist_Kigyo(aplngSelKigyo, apblnBumonExist) Then
	    Exit Sub
	End If
	
	
	'[M_在庫ｺﾝﾄﾛｰﾙ]の情報取得
	If Not afGetZaikoCtrl_Info(aplngSelKigyo, apblnTheoreticalValueFlg) Then
	    Exit Sub
	End If
    
    

End Sub

Function afCheckBumonExist_Kigyo(ByVal vlngKigyoCd, ByRef rblnBumonExist)
'************************************************************************
'*  関数名      : Function afCheckBumonExist_Kigyo()
'*  機能概要    : 選択企業に部門が存在するかチェックする
'*  引数        : ByVal vlngKigyoCd     : 企業CD(IN)
'*              : ByRef rblnBumonExist  : 部門存在フラグ(OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afCheckBumonExist_Kigyo = False
    
    If vlngKigyoCd = 0 Then
        '選択無しの場合は無条件にTrueとする
        rblnBumonExist = True
        afCheckBumonExist_Kigyo = True
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = ""
	xSql = xSql & " SELECT 1 WHERE EXISTS (SELECT * FROM [M_部門] WITH(NOLOCK) WHERE [企業CD] = ?)"
	Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afCheckBumonExist_Kigyo(kigyochange_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	    rblnBumonExist = False
	    afCheckBumonExist_Kigyo = True    
	Case SQL_SUCCESS
	    rblnBumonExist = True
	    afCheckBumonExist_Kigyo = True
	End Select
    
    Set xParameterList = Nothing
    

End Function

Sub asCreateHtml_KigyoChange_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoChange_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidKigyoChangeResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
