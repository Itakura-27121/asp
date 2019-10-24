<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　　　  : Rev 12.6.7 新規作成 by 小川
'*  　　　　        : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>

<%
'************************************************************************
' 定数宣言
'************************************************************************
Const P_CON_BUSHO_KANNRI_KIGYO = 0 '部署管理単位 企業単位
Const P_CON_BUSHO_KANNRI_TENPO = 1 '部署管理単位 店舗単位

'************************************************************************
' 変数宣言
'************************************************************************
Dim agTblKigyoData()			'検索結果データ
%>

<%
Function afGetKigyoInfo()
'************************************************************************
'*  関数名　　: Function afGetKigyoInfo() 
'*  版数　　　: 001
'*  機能概要　: 企業情報を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.7 新規作成 by 小川
'************************************************************************
Dim xSql
Dim xTempCnt
	
	afGetKigyoInfo = False
	
	'対象の企業情報を取得
	xSql = "SELECT 決算月, 決算日, 年度ﾌﾗｸﾞ, 月度ﾌﾗｸﾞ FROM M_企業" & _
		   " WHERE 企業CD = " & aplngKigyoCd
	
	Select Case cfMkArraySearchData(xSql, xTempCnt, agTblKigyoData, False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetKigyoInfo(kensaku.asp):" & _
							    err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			exit function
		Case SQL_SUCCESS
	End Select
	
	afGetKigyoInfo = True

End Function
%>

<%
Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名　　: Sub asKensakuMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.7 新規作成 by 小川
'*  　　　　  : Rev 15.8.19 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xInitTenpo
Dim xInitBusho
	
	'店舗、部署の初期値を設定	
	If apintKbn = 1 Then
		xInitTenpo = Request("selTenpoList")
	End If
	
	xInitBusho = Request("selBushoList")
%>

<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" 
      target="_self" method="POST" onsubmit="return false">

<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
  <table width="100%" align="left" class="tbl_radius tbl_border">
	
    <!-- 店舗名 -->
    <% if apintKbn = 1 then '本部ﾛｸﾞｲﾝ時のみ店舗を表示 %>
	<tr>
	    <td width="100px" class="cell_header_search TenpoSearchAreaOpener">店舗名
	      <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
		       class="img_button" width="20px" height="20px">
	    </td>
	    <td class="cell_field">
	      <input type="hidden" id="idSel_TenpoList" name="Sel_TenpoList" value="0">
	      <select name="selTenpoList" id="idTenpoSelector" class="sel_100per"></select>
	      <input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=xInitTenpo%>">
	      <input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
	    </td>
	<% else 
		'店舗ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ店舗CDのIndex %>
		<input type="hidden" name="selTenpoList" 
		       value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
		
	<% end if %>
	</tr>
    
    <!-- 部署名 -->
	<tr>
	    <td width="100px" class="cell_header">部署名</td>
	    <td nowrap height="20px" class="cell_field">
		  	<input type="hidden" id="idBushoSelector_InitValue"       name="Select_Busho_InitValue" value="<%=xInitBusho%>">
            <input type="hidden" id="idBushoSelector_FlagNoSelect"    name="Select_Busho_InitValue" value="0">
            <input type="hidden" id="idBushoSelector_FlagManageBusho" name="Select_Busho_InitValue">
            <input type="hidden" id="idBushoSelector_ShiborikomiKbn"  name="Select_Busho_InitValue" value="1" aspitignore="true">
            <input type="hidden" id="idFlagManageBusho"               name="idFlagManageBusho" aspitignore="true">
            <% If apblnOnlyKigyoBusho Then %>
            <input type="hidden" id="idBushoSelector_IdTenpoSelect"   name="Select_Busho_InitValue" value="">
            <% Else %>
            <input type="hidden" id="idBushoSelector_IdTenpoSelect"   name="Select_Busho_InitValue" value="idTenpoSelector">
            <% End If %>
		    <select id="idBushoSelector" name='selBushoList' class='sel_100per' style="display:none;"></select>
		</td>
	</tr>
  </table>
</td></tr>
</table>

<!-- 検索部固有hidden項目 -->
	<input type="hidden" name="hidPhase">

<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"          value="<%=apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd"  value="<%=aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"   value="<%=apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"    value="<%=P_CON_TENPO%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"      value="<%=apstrSysDate%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd"  value="<%=aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">

	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensaku">

<%  'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml() %>
    
 </form>
<%
End Sub
%>