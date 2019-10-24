<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="config_shain_Control.asp"-->
<%
'************************************************************************
'*  ファイル名  : config_shain_ajax.asp
'*  機能概要    : SQLデータ取得のajax処理
'*  備考        : 現状、使っているのは研修者情報のみ
'*              : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	'■変数宣言
	Dim xRequestDataMap
	Dim agstrKintaiK()		'勤怠基本マスタ
	Dim xblnKintaiKExistFlg	'勤怠基本マスタ存在ﾌﾗｸﾞ
	
	'■定数宣言
		'従業員データ関連定数( from M_勤怠基本マスタ）
	Const P_CON_COL_KIHON_LAST			= 12
	Const P_CON_COL_KIHON_KENSYU_KANRYOJI_SYORIKUBUN			= 2
	Const P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_KUBUN				= 3
	Const P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_GETUHI_KUBUN		= 4
	Const P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN					= 5
	Const P_CON_COL_KIHON_PART_KENSYU_KIKAN_KUBUN				= 6
	Const P_CON_COL_KIHON_PART_KENSYU_KIKAN_GETUHI_KUBUN		= 7
	Const P_CON_COL_KIHON_PART_KENSYU_KIKAN						= 8
	Const P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_KUBUN				= 9
	Const P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_GETUHI_KUBUN		= 10
	Const P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN					= 11
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	Set xRequestDataMap		= New RequestDataMap
	apstrTenpoCd			= xRequestDataMap.GetStr("selTenpo")
	If afIsTMF611() Then
		agstrKigyoCd = cfNullToDefault(CStr(Request("hidKigyoCd")), CStr(SESSION("WK_ComCD")))
	Else
		agstrKigyoCd = CStr(SESSION("WK_ComCD"))
	End If

	
	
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
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateHTML(xblnKintaiKExistFlg)
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	If Not(asGetKintaiK()) Then
		xblnKintaiKExistFlg = False
		Exit Sub
	End If
	xblnKintaiKExistFlg = True
End Sub



Sub asCreateHTML(KintaiKihonExistFlg)
'************************************************************************
'*  関数名      : Sub asCreateJSON_BackData()
'*  機能概要    : 結果HTML返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If( KintaiKihonExistFlg = True )Then
	%>
		<input type="hidden" id="hidRdoKensyukikanKubun_FromKihonM_syain" name="hidRdoKensyukikanKubun_FromKihonM_syain" value="<% = agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_KUBUN, 0) %>">
		<input type="hidden" id="hidRdoKensyukikanGatuhiTanni_FromKihonM_syain" name="hidRdoKensyukikanGatuhiTanni_FromKihonM_syain" value="<% = agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_GETUHI_KUBUN, 0) %>">
		<input type="hidden" id="hidKensyukikan_FromKihonM_syain" name="hidKensyukikan_FromKihonM_syain" value="<% = agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN, 0) %>">
		<input type="hidden" id="hidRdoKensyukikanKubun_FromKihonM_part" name="hidRdoKensyukikanKubun_FromKihonM_part" value="<% = agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN_KUBUN, 0) %>">
		<input type="hidden" id="hidRdoKensyukikanGatuhiTanni_FromKihonM_part" name="hidRdoKensyukikanGatuhiTanni_FromKihonM_part" value="<% = agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN_GETUHI_KUBUN, 0) %>">
		<input type="hidden" id="hidKensyukikan_FromKihonM_part" name="hidKensyukikan_FromKihonM_part" value="<% = agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN, 0) %>">
		<input type="hidden" id="hidRdoKensyukikanKubun_FromKihonM_arbeit" name="hidRdoKensyukikanKubun_FromKihonM_arbeit" value="<% = agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_KUBUN, 0) %>">
		<input type="hidden" id="hidRdoKensyukikanGatuhiTanni_FromKihonM_arbeit" name="hidRdoKensyukikanGatuhiTanni_FromKihonM_arbeit" value="<% = agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_GETUHI_KUBUN, 0) %>">
		<input type="hidden" id="hidKensyukikan_FromKihonM_arbeit" name="hidKensyukikan_FromKihonM_arbeit" value="<% = agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN, 0) %>">
		<input type="hidden" id="hidKensyusyaInfoSyuseiBtnClickedFlg" name="hidKensyusyaInfoSyuseiBtnClickedFlg" value="<%=cfNullToDefault(Request("hidBtnClickFlg"),0)%>" >
		<input type="hidden" id="hidJugyoinKihonInfoEditFlg" value="1" >
		<% If( ISNULL(agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN,0)) = false OR _
			ISNULL(agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN,0)) = false  OR _
			 ISNULL(agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN,0)) = false ) Then %>
		<input type="hidden" id="KensyuKihonInfoExist" name="KensyuKihonInfoExist" value="1">
		<% Else %>
		<input type="hidden" id="KensyuKihonInfoExist" name="KensyuKihonInfoExist" value="0">
		<% End If %>
	<%
	Else
	%><input type="hidden" id="KensyuKihonInfoExist" name="KensyuKihonInfoExist" value="0">
	  <input type="hidden" id="BfrKensyuKihonInfoExist" name="BfrKensyuKihonInfoExist" value="<%= cfIIf( Request("BfrKensyuKihonInfoExist") = "0" , "0" , "1" ) %>" >
	  <input type="hidden" id="hidKensyusyaInfoSyuseiBtnClickedFlg" name="hidKensyusyaInfoSyuseiBtnClickedFlg" value="0" >
	  <input type="hidden" id="hidJugyoinKihonInfoEditFlg" value="1" >
	<%
	End If
	%>	<input type="hidden" id="BfrKensyuKihonInfoExist" name="BfrKensyuKihonInfoExist" value="<%= Request("BfrKensyuKihonInfoExist")%>" ><%
End Sub
%>
