<!-- kensaku.asp -->
<%
'************************************************************************
'*  ﾌｧｲﾙ名　　　: kesaku.asp
'*  機能概要　　: 検索画面を表示
'*  備考　　　　:
'*  更新履歴　  : Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*  　　　　    : Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'■定数宣言
Const P_CON_BUSHO_KANNRI_KIGYO = 0 '部署管理単位 企業単位用
Const P_CON_BUSHO_KANNRI_TENPO = 1 '部署管理単位 店舗単位用


'■変数宣言
' --- 検索条件 ---
Dim apstrTenpoInit			'店舗選択初期値
Dim apstrBushoInit			'部署選択初期値

%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*  　　　　  : Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xSql		'SQL文字列
Dim xCnt		'件数
Dim xData()		'決算ﾃﾞｰﾀ
Dim xDefMonth   '初期表示月
Dim xDefDay	    '初期表示日付
Dim xGatudo     '月度
Dim xKessanD	'決算日
Dim xGatsudoFlg '月度ﾌﾗｸﾞ
Dim xSysDate	'ｼｽﾃﾑ日付
Dim xTemp
Dim xCol
Dim xTo
    
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	xSql =     "Select 決算日,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngKigyoCd & "" 
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & _
											"【SQL】" & xSql, "Error",apstrPGID)
			apintErrorCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintErrorCd = 1
			Exit Function
		Case SQL_SUCCESS
	End Select
		
	'決算日を求める
	xKessanD = right("00" & clng(xData(0,0)),2)  '決算日
	xGatsudoFlg = CLng(xData(1,0))		         '月度ﾌﾗｸﾞ
	
	'初期表示日付を算出
	If apintKbn = 1 Then
		'本部の場合=売上初期日付
		xCol = 2
	Else
		'店舗の場合=店舗売上初期日付
		xCol = 3
	End If
	
	If xData(xCol,0)="" Or isNull(xData(xCol,0)) Then
		xTemp = 0
	Else
		xTemp = xData(xCol,0)
	End If
	xDefDay = Format(DateAdd("d",-1*CLng(xTemp),xSysDate),"yyyy/mm/dd")
	
	'初期表示月度を検索
	Call csGetGetudo(xDefDay,xKessanD,xGatsudoFlg,xDefMonth)
	
	'閉店の基点日を取得
    Call csGetGetudoDate(xDefMonth,xKessanD,xGatsudoFlg,apstrKiten,xTo)
	
	afGetHiduke = True

End Function
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名　　: Sub asSetSearchItem() 
'*  機能概要　: 検索条件設定処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'************************************************************************

	'処理フェーズが検索、再計算、または更新の場合、検索条件はRequestパラメータより取得
	If apstrPhase = P_CON_UPDATE Then
		apstrBushoInit = Request("selMeisaiBushoList")
		
		If apintKbn = 1 Then
			apstrTenpoInit = Request("selMeisaiTenpoList")
		End If
	Else
		apstrBushoInit = Request("selBushoList")
		
		If apintKbn = 1 Then
			apstrTenpoInit = Request("selTenpoList")
		End If
	End If
	
End Sub
%>

<%
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*	　　　　　: Rev 15.8.10  No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************

	'検索条件初期値セット
	asSetSearchItem()
%>
<!--HTML本文開始-->
    <form name="frmKensaku" id="idFrmKensaku" action="../<%=LCase(apstrPGID)%>/default.asp" target="_self"
		  method="POST" onsubmit="return false">
  <!--検索条件ヘッダ-->
  <table width="100%">
  <tr><td>
      <table align="left" class="tbl_radius tbl_border" style="width:100%;">


	<!-- 店舗名 -->
		<%'本部ログイン時のみ表示 %>
		<% If apintKbn = 1 Then %>
		  <tr>
		    <td width="102px" class="cell_header_search TenpoSearchAreaOpener">店舗名
			  <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
				   class="img_button" width="20px" height="20px">
			</td>
			<td width="320px" class="cell_field">
				<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
		        <select id="idTenpoSelector" name='selTenpoList' class='sel_100per' style="display:none;" 
		                onchange="asjGetWorkConfig();"></select>
			</td>
		  </tr>
		<% Else %>
		  <input type="hidden" name="selTenpoList" 
			     value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">  
		<% End If %>
	
	<!-- 部署名 -->
		<tr>
		  <td width="102px" class="cell_header">部署名</td>
		  <td width="320px" class="cell_field">
		  	<input type="hidden" id="idBushoSelector_InitValue"       name="Select_Busho_InitValue" value="<%=apstrBushoInit%>">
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

	<!-- 説明文 -->
		<tr>
		  <td class="cell_field cell_center" colspan=2">
		      <div id="divMessage"></div>
		  </td>
		</tr>
	  </table>
  </td></tr>
  </table>
<%  '隠し項目作成
	Call asMakeCommonHiddenHTML() %>
</form>
<%
End Sub
%>

<%
Sub asMakeCommonHiddenHTML()
'************************************************************************
'*  関数名　　: Sub asMakeCommonHiddenHTML() 
'*  機能概要　: 隠し項目HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'************************************************************************
%>
<!-- 検索部固有hidden項目 -->
	<input type="hidden" name="hidPhase">

<!-- 店舗Select変更時のajax処理用 -->
	<input type="hidden" id="hidDelayExecuteFunctionName" value="">
	<input type="hidden" id="hidDelayExecuteID" value="">
	
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
	<input type="hidden" id="idSelect_Busho_FlagNoSelect" name="Select_Busho_FlagNoSelect" value="0">

	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensaku">

<%  'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
End Sub
%>