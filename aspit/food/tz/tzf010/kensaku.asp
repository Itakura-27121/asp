<!-- kensaku.asp Rev 17.6.8 -->
<%
'************************************************************************
'*	ファイル名　: kensaku.asp
'*  機能概要　　: 検索条件を表示
'*  備考　　　　:
'*  更新履歴    : Rev 13.3.19 新規作成 by tamura
'*          　  : Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　  : Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./kensaku_js.asp"-->
<%
'変数宣言

Dim apstrSelYF					'対象期間(FROM)年(日)
Dim apstrSelMF					'対象期間(FROM)月(日)
Dim apstrSelDF					'対象期間(FROM)日(日)
Dim apstrSelYT					'対象期間(TO)年(日)
Dim apstrSelMT					'対象期間(TO)月(日)
Dim apstrSelDT					'対象期間(TO)日(日)
Dim apStrSelYear                '検索条件(年)
Dim apStrSelMonth               '検索条件(月)
Dim apStrSelDate                '検索条件(日)


Dim apLngKigyoCd		'所属企業コード
Dim apStrKitenDay       '基点日
Dim apStrRdoJyoken      '検索条件(ラジオボタン)

Dim apStrResetSelNendo  '年選択値(リセット用)
Dim apStrResetSelMonth  '月度選択値(リセット用)
Dim apStrResetRdoJyoken '検索条件選択値(リセット用)
Dim apIntResetTenpoIdx  '店舗選択インデックス値(リセット用)


Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: True : 成功,False : 失敗
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
Dim xStrSql			'SQL文字列
Dim xIntKensu		'件数
Dim xStrData()		'決算データ
Dim xStrNendo		'年
Dim xStrGetudo		'月度
Dim xNendoFlg	'--- 年度ﾌﾗｸﾞ
Dim xGetudoFlg  '--- 月度ﾌﾗｸﾞ
Dim xNendo		'--- 年度
Dim xDefMonth	'--- 月度
Dim xTo
Dim xStrKessanM
Dim xStrKessanD
	
  afGetHiduke = False
		
	'決算月・決算日を抽出
	xStrSql = "SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	xStrSql = xStrSql & " FROM M_企業"
	xStrSql = xStrSql & " WHERE 企業CD=" & apLngKigyoCd

	Select Case cfMkArraySearchData(xStrSql,xIntKensu,xStrData,False)
	Case SQL_NG
	  agintError = SQL_NG
	  Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
	  Exit Function
	Case SQL_DATA_NONE
	  agintError = 1
	  Exit Function
	Case Else
	End Select

	'年度フラグ,月度フラグ
	xNendoFlg = xStrData(2,0)
	xGetudoFlg = xStrData(3,0)
		
	'月・日の累計期間を算出するときに比較する
	xStrKessanM = right("00" & Clng(xStrData(0,0)),2)
	xStrKessanD = right("00" & Clng(xStrData(1,0)),2)
			
	'月度を検索
	Call csGetGetudo(apStrSysDate, xStrKessanD, xGetudoFlg, xStrGetudo)
	'年度を検索
	Call csGetGetudoDate(xStrGetudo,xStrKessanD,xGetudoFlg,apstrKitenDay,xTo)
	'年度を検索
	xStrNendo = cfGetTaisyoNendo(xStrGetudo,xStrKessanM,xStrKessanD,xNendoFlg,xGetudoFlg)
	
	
  afGetHiduke = True

End Function

Sub asMakeKensakuHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************
  Dim xIntIdx		'カウンタ
%>
<br>
  <form id="frmSearch" name="frmSearch" method="post" action="default.asp">
    <table class="tbl_radius" width="100%">
      <tr>
        <td class="common_search_cell_header" style="width:100px">
          表示件数
        </td>
        <td class="cell_field tbl_border" style="width:620px">
          <select id="selKensu" name="selKensu" class="selNum3">
            <option value="5">5</option>
            <option value="10" selected>10</option>
            <option value="15">15</option>
            <option value="20">20</option>
            <option value="25">25</option>
            <option value="50">50</option>
            <option value="100">100</option>
          </select>&nbsp;件
        </td>
      </tr>
      <% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
	  <tr>
	    <td class='cell_header_search ExistsKigyoSearchAreaOpener'>
	    企業名
		  <img src="<%=G_CON_IMG_ICON_SEARCH_ICON_TA%>" id="imgKigyoSearch"
              style="HEIGHT: 20px; WIDTH: 40px; VERTICAL-ALIGN: middle" 
		       class="img_button ExistsKigyoSearchAreaOpener">
	    </td>
		<td class='cell_field' style="width:610px;">
			<select id="idExistsKigyoSelector" name="hidSelKigyoCd" class="sel_100per"></select>
		</td>
      </tr>
      <input type="hidden" id="idExistsTenpoSelector" name="hidSelTenpoCd" value="0">
      <% else %>
	  <tr>
	    <td class="cell_header_search TenpoSearchAreaOpener">
		  店舗名
		  <img src="<%=G_CON_IMG_ICON_SEARCH_ICON_TA%>" id="imgTenpoSearch" 
              style="HEIGHT: 20px; WIDTH: 40px; VERTICAL-ALIGN: middle" 
		       class="img_button TenpoSearchAreaOpener" >
		</td>
		<td nowrap class="cell_field tbl_border" style="width:610px;">
		  <select id="idExistsTenpoSelector" name="hidSelTenpoCd" class="sel_100per">
		  </select>
		</td>
	  </tr>
      <input type="hidden" name="hidSelKigyoCd" value="<%= apLngKigyoCd %>">
      <% End If %>
      <tr>
        <td class="common_search_cell_header">
          売上日
        </td>
        <td class="cell_field cell_select_field">
			<% Call asSetDateFeild %>
        </td>
      </tr>
	  <tr>
	    <td nowrap class="common_search_cell_header">
		  検索条件
		</td>
		<td nowrap class="cell_field tbl_border">
		  <input type="radio" id="rdoJyoKen1" name="rdoJyoken" value="1" <% If apStrRdoJyoken = "1" Then Response.Write "checked" End If %>>
          <label for="rdoJyoKen1">企業･店舗</label>
          <input type="radio" id="rdoJyoKen2" name="rdoJyoken" value="2" <% If apStrRdoJyoken = "2" Then Response.Write "checked" End If %>>
          <label for="rdoJyoKen2">売上日</label>
		</td>
	  </tr>
	  <tr>
	    <td>
		</td>
		<td class="cell_right">
		  <%'リセットボタン%>						
		  <img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="asjSearchReset();" alt="入力リセット" style="margin-top:5px;">
		</td>
	  </tr>
	</table>
	<input type="hidden" id="hidPhase" name="hidPhase">
	<input type="hidden" id="hidSelTenpoCd" name="hidSelTenpoCd">
	<input type="hidden" id="hidSelTenpoName" name="hidSelTenpoName" value="<%= Request("hidSelTenpoName") %>">
	<input type="hidden" id="hidSelKigyoName" name="hidSelKigyoName" value="<%= Request("hidSelKigyoName") %>">
	
	<input type="hidden" id="hidRdoJyoKen" name="hidRdoJyoKen" value="<%= Request("hidRdoJyoKen") %>">
	<input type="hidden" id="hidselNendo" name="hidselNendo" value="<%= Request("selNendo") %>">
	<input type="hidden" name="hidInputChk" value="0">
	
	<% '共通セレクト用hidden項目%>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apIntKBN %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apLngKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LOGONID") %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%=apstrKitenDay%>">
	<input type="hidden" id="idSelect_Common_ExistsTable"  name="Select_Common_ExistsTable"  value="AK_日別売上F">
	<input type="hidden" id="idSelect_Common_ExistsTenpoJoinSu"  name="Select_Common_ExistsTenpoJoinSu" value="2">
	<input type="hidden" id="idSelect_ExistsTenpo_InitValue" name="Select_ExistsTenpo_FlagNoSelect" value="1">
	<input type="hidden" id="idSelect_ExistsKigyo_FlagNoSelect" name="Select_ExistsKigyo_FlagNoSelect" value="1">
	<input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="frmSearch">
	
    <input type="hidden" id="selUpdDateYearFrom">
    <input type="hidden" id="selUpdDateMonthFrom">
    <input type="hidden" id="selUpdDateDayFrom">
    <input type="hidden" id="selUpdDateYearTo">
    <input type="hidden" id="selUpdDateMonthTo">
    <input type="hidden" id="selUpdDateDayTo">
	
	<% 'セッションチェック用hidden項目
	   Call csSessionCheck_hiddenHtml() %>
  </form>
<br>
<%
End Sub
%>

<%
Sub asSetDateFeild()
'************************************************************************
'*  関数名		: Sub asSetDateFeild() 
'*  機能概要	: 売上日のｾｯﾄ(営業日確定)
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
'--- 初期表示日
Dim xYear	'--- 年
Dim xMonth	'--- 月
Dim xDay	'--- 日


	xYear	= Year(apStrSysDate)
	xMonth	= Month(apStrSysDate)
    xDay	= Day(apStrSysDate)
%>	
	<span id="id_From" style>
		<% '--- 開始年 %>
        <%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelYearFrom" name="selYearFrom" class="selNum4" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, "", "", false) %>
			</select>
			<input type="hidden" id="idSelResetYearFrom" name="selResetYearFrom" value="">
        <% Else %>
			<select id="idSelYearFrom" name="selYearFrom" class="selNum4" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, "", "", false) %>
			</select>
			<input type="hidden" id="idSelResetYearFrom" name="selResetYearFrom" value="">
		<%end if%>
		年
		<% '--- 開始月 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelMonthFrom" name="selMonthFrom" class="selNum2" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, "", 0, false) %>
			</select>
			<input type="hidden" id="idSelResetMonthFrom" name="selResetMonthFrom" value="0">
		<% Else %>
			<select id="idSelMonthFrom" name="selMonthFrom" class="selNum2" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, "", "", false) %>
			</select>
			<input type="hidden" id="idSelResetMonthFrom" name="selResetMonthFrom" value="">
		<%end if%>
		月
		<% '--- 開始日 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelDayFrom" name="selDayFrom" class="selNum2" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, "", 0, false) %>
			</select>
			<input type="hidden" id="idSelResetDayFrom" name="selResetDayFrom" value="0">
		<% Else %>
			<select id="idSelDayFrom" name="selDayFrom" class="selNum2" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, "", "", false) %>
			</select>
			<input type="hidden" id="idSelResetDayFrom" name="selResetDayFrom" value="">
		<%end if%>
		日
		<span id="selYoubiFrom"></span>&nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
               onclick="csSetCalender('idSelYearFrom','idSelMonthFrom','idSelDayFrom','売上日From','',afGetYoubiFrom,'<%= Clng(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Clng(Left(apStrSysDate,4))%>',10,100);">
	</span>
	<span id="id_To" style>
		&nbsp;～&nbsp;
		<% '--- 終了年 %>
        <%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelYearTo" name="selYearTo" class="selNum4" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, "", "", false) %>
			</select>
			<input type="hidden" id="idSelResetYearTo" name="selResetYearTo" value="">
        <% Else %>
			<select id="idSelYearTo" name="selYearTo" class="selNum4" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, "", "", false) %>
			</select>
			<input type="hidden" id="idSelResetYearTo" name="selResetYearTo" value="">
		<%end if%>
		年
		<% '--- 終了月 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelMonthTo" name="selMonthTo" class="selNum2" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, "", 0, false) %>
			</select>
			<input type="hidden" id="idSelResetMonthTo" name="selResetMonthTo" value="0">
		<% Else %>
			<select id="idSelMonthTo" name="selMonthTo" class="selNum2" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, "", "", false) %>
			</select>
			<input type="hidden" id="idSelResetMonthTo" name="selResetMonthTo" value="">
		<%end if%>
		月
		<% '--- 終了日 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelDayTo" name="selDayTo" class="selNum2" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, "", 0, false) %>
			</select>
			<input type="hidden" id="idSelResetDayTo" name="selResetDayTo" value="0">
		<% Else %>
			<select id="idSelDayTo" name="selDayTo" class="selNum2" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(1, 31, 1, 2,"", "", false) %>
			</select>
			<input type="hidden" id="idSelResetDayTo" name="selResetDayTo" value="">
		<%end if%>
		日
		<span id="selYoubiTo"></span>&nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
               onclick="csSetCalender('idSelYearTo','idSelMonthTo','idSelDayTo','売上日To','',afGetYoubiTo,'<%= Clng(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Clng(Left(apStrSysDate,4))%>',10,100);">
	</span>
<%
End Sub

Sub asMakeUribiUpdKensakuHTML()
'************************************************************************
'*  関数名　　: Sub asMakeUribiUpdKensakuHTML() 
'*  機能概要　: HTML文作成(売上日更新)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************
  Dim xIntIdx		'カウンタ
%>
<br>
  <form id="frmSearch" name="frmSearch" method="post" action="default.asp">
    <table class="tbl_radius">
      <tr>
        <td class="common_search_cell_header" style="width:100px">
          表示件数
        </td>
        <td class="cell_field tbl_border" style="width:580px">
          <select id="selKensu" name="selKensu" class="selNum3">
            <option value="5">5</option>
            <option value="10" selected>10</option>
            <option value="15">15</option>
            <option value="20">20</option>
            <option value="25">25</option>
            <option value="50">50</option>
            <option value="100">100</option>
          </select>&nbsp;件
        </td>
      </tr>
      <% If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
	  <tr>
	    <td class='cell_header_search ExistsKigyoSearchAreaOpener'>
	    企業名
		  <img src="<%=G_CON_IMG_ICON_SEARCH_ICON_TA%>" id="imgKigyoSearch" 
               style="HEIGHT: 20px; WIDTH: 40px; VERTICAL-ALIGN: middle" 
		       class="img_button ExistsKigyoSearchAreaOpener">
	    </td>
		<td class='cell_field'>
			<select id="idExistsKigyoSelector" name="hidSelKigyoCd" class="sel_100per"></select>
		</td>
      </tr>
      <% else%>
		<input type="hidden" name="hidSelKigyoCd" value="<%= apLngKigyoCd %>">
      <% End If %>
	  <tr>
	    <td class="cell_header_search TenpoSearchAreaOpener">
		  店舗名
		  <img src="<%=G_CON_IMG_ICON_SEARCH_ICON_TA%>" id="imgTenpoSearch" 
               style="HEIGHT: 20px; WIDTH: 40px; VERTICAL-ALIGN: middle" 
		       class="img_button TenpoSearchAreaOpener">
		</td>
		<td nowrap class="cell_field tbl_border">
		  <select id="idExistsTenpoSelector" name="hidSelTenpoCd" class="sel_100per">
		  </select>
		</td>
	  </tr>      
      <tr>
        <td class="common_search_cell_header">
          売上日
        </td>
        <td class="cell_field cell_select_field">
			<% Call asSetUribiUpd_UribiFeild %>
        </td>
      </tr>
      <%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>     
      <tr>
        <td class="common_search_cell_header">
          更新日付
        </td>
        <td class="cell_field cell_select_field">
			<% Call asSetUribiUpd_UpdDateFeild %>
        </td>
      </tr>
      <%end if%>
	  <tr>
	    <td nowrap class="common_search_cell_header">
		  検索条件
		</td>
		<td nowrap class="cell_field tbl_border">
		  <input type="radio" id="rdoJyoKen1" name="rdoJyoken" value="1" <% If apStrRdoJyoken = "1" Then Response.Write "checked" End If %>>
          <label for="rdoJyoKen1">企業･店舗</label>
          <input type="radio" id="rdoJyoKen2" name="rdoJyoken" value="2" <% If apStrRdoJyoken = "2" Then Response.Write "checked" End If %>>
          <label for="rdoJyoKen2">売上日</label>
		</td>
	  </tr>
	  <tr>
	    <td>
		</td>
		<td class="cell_right">
		  <%'リセットボタン%>						
		  <img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="asjSearchReset();" alt="入力リセット" style="margin-top:5px;">
		</td>
	  </tr>
	</table>
	<input type="hidden" id="hidPhase" name="hidPhase">
	<input type="hidden" id="hidSelTenpoCd" name="hidSelTenpoCd">
	<input type="hidden" id="hidSelTenpoName" name="hidSelTenpoName" value="<%= Request("hidSelTenpoName") %>">
	<input type="hidden" id="hidSelKigyoName" name="hidSelKigyoName" value="<%= Request("hidSelKigyoName") %>">

	<input type="hidden" id="hidRdoJyoKen" name="hidRdoJyoKen" value="<%= Request("hidRdoJyoKen") %>">
	<input type="hidden" id="hidselNendo" name="hidselNendo" value="<%= Request("selNendo") %>">
	<input type="hidden" name="hidInputChk" value="0">
	
	<% '共通セレクト用hidden項目%>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apIntKBN %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apLngKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LOGONID") %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%=apstrKitenDay%>">
	<input type="hidden" id="idSelect_Common_ExistsTable"  name="Select_Common_ExistsTable"  value="M_売上基本">
	<input type="hidden" id="idSelect_Common_ExistsTenpoJoinSu"  name="Select_Common_ExistsTenpoJoinSu" value="1">	
	<input type="hidden" id="idSelect_ExistsTenpo_FlagNoSelect" name="Select_ExistsTenpo_FlagNoSelect" value="1">
	<input type="hidden" id="idSelect_ExistsKigyo_FlagNoSelect" name="Select_ExistsKigyo_FlagNoSelect" value="0">
	<input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="frmSearch">
	<% 'セッションチェック用hidden項目
	   Call csSessionCheck_hiddenHtml() %>
  </form>
<br>
<%
End Sub

Sub asSetUribiUpd_UribiFeild()
'************************************************************************
'*  関数名		: Sub asSetUribiUpdDateFeild() 
'*  機能概要	: 売上日のｾｯﾄ(売上日更新)
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
'--- 初期表示日
Dim xYear	'--- 年
Dim xMonth	'--- 月
Dim xDay	'--- 日


	xYear	= Year(apStrSysDate)
	xMonth	= Month(apStrSysDate)
    xDay	= Day(apStrSysDate)
%>	
	<span id="id_From" style>
		<% '--- 開始年 %>
        <%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelYearFrom" name="selYearFrom" class="selNum4" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, "", "", false) %>
			</select>
			<input type="hidden" id="idSelResetYearFrom" name="selResetYearFrom" value="">
        <% Else %>
			<select id="idSelYearFrom" name="selYearFrom" class="selNum4" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, cfZeroFmt(cstr(xYear),4), null, false) %>
			</select>
			<input type="hidden" id="idSelResetYearFrom" name="selResetYearFrom" value="<%=Left(apStrSysDate,4)%>">
		<%end if%>
		年
		<% '--- 開始月 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelMonthFrom" name="selMonthFrom" class="selNum2" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, "", 0, false) %>
			</select>
			<input type="hidden" id="idSelResetMonthFrom" name="selResetMonthFrom" value="0">
		<% Else %>
			<select id="idSelMonthFrom" name="selMonthFrom" class="selNum2" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), null, false) %>
			</select>
			<input type="hidden" id="idSelResetMonthFrom" name="selResetMonthFrom" value="<%=cfZeroFmt(cstr(xMonth),2)%>">
		<%end if%>
		月
		<% '--- 開始日 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelDayFrom" name="selDayFrom" class="selNum2" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, "", 0, false) %>
			</select>
			<input type="hidden" id="idSelResetDayFrom" name="selResetDayFrom" value="0">
		<% Else %>
			<select id="idSelDayFrom" name="selDayFrom" class="selNum2" onchange="afGetYoubiFrom()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), null, false) %>
			</select>
			<input type="hidden" id="idSelResetDayFrom" name="selResetDayFrom" value="<%=cfZeroFmt(cstr(xDay),2)%>">
		<%end if%>
		日
		<span id="selYoubiFrom"></span>&nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
               onclick="csSetCalender('idSelYearFrom','idSelMonthFrom','idSelDayFrom','売上日From','',afGetYoubiFrom,'<%= Clng(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Clng(Left(apStrSysDate,4))%>',10,100);">
	</span>
	<span id="id_To" style>
		&nbsp;～&nbsp;
		<% '--- 終了年 %>
        <%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelYearTo" name="selYearTo" class="selNum4" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, cfZeroFmt(cstr(xYear),4), "", false) %>
			</select>
        <% Else %>
			<select id="idSelYearTo" name="selYearTo" class="selNum4" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, cfZeroFmt(cstr(xYear),4), null, false) %>
			</select>
		<%end if%>
		年
		<input type="hidden" id="idSelResetYearTo" name="selResetYearTo" value="<%=Left(apStrSysDate,4)%>">
		<% '--- 終了月 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelMonthTo" name="selMonthTo" class="selNum2" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), 0, false) %>
			</select>
		<% Else %>
			<select id="idSelMonthTo" name="selMonthTo" class="selNum2" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), null, false) %>
			</select>
		<%end if%>
		月
		<input type="hidden" id="idSelResetMonthTo" name="selResetMonthTo" value="<%=cfZeroFmt(cstr(xMonth),2)%>">
		<% '--- 終了日 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelDayTo" name="selDayTo" class="selNum2" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), 0, false) %>
			</select>
		<% Else %>
			<select id="idSelDayTo" name="selDayTo" class="selNum2" onchange="afGetYoubiTo()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), null, false) %>
			</select>
		<%end if%>
		日
		<input type="hidden" id="idSelResetDayTo" name="selResetDayTo" value="<%=cfZeroFmt(cstr(xDay),2)%>">
		<span id="selYoubiTo"></span>&nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
               onclick="csSetCalender('idSelYearTo','idSelMonthTo','idSelDayTo','売上日To','',afGetYoubiTo,'<%= Clng(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Clng(Left(apStrSysDate,4))%>',10,100);">
	</span>
<%
End Sub

Sub asSetUribiUpd_UpdDateFeild()
'************************************************************************
'*  関数名		: Sub asSetUribiUpd_UpdDateFeild() 
'*  機能概要	: 更新日付のｾｯﾄ
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
'--- 初期表示日
Dim xYear	'--- 年
Dim xMonth	'--- 月
Dim xDay	'--- 日


	xYear	= Year(apStrSysDate)
	xMonth	= Month(apStrSysDate)
    xDay	= Day(apStrSysDate)
%>	
	<span id="id_UpdDateFrom" style>
		<% '--- 開始年 %>
        <%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelUpdDateYearFrom" name="selUpdDateYearFrom" class="selNum4" onchange="afGetYoubiUpdDateFrom()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, "", "", false) %>
			</select>
        <% Else %>
			<select id="idSelUpdDateYearFrom" name="selUpdDateYearFrom" class="selNum4" onchange="afGetYoubiUpdDateFrom()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, cfZeroFmt(cstr(xYear),4), null, false) %>
			</select>
		<%end if%>
		年
		<input type="hidden" id="idSelResetUpdDateYearFrom" name="selResetUpdDateYearFrom" value="">
		<% '--- 開始月 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelUpdDateMonthFrom" name="selUpdDateMonthFrom" class="selNum2" onchange="afGetYoubiUpdDateFrom()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, "", 0, false) %>
			</select>
		<% Else %>
			<select id="idSelUpdDateMonthFrom" name="selUpdDateMonthFrom" class="selNum2" onchange="afGetYoubiUpdDateFrom()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), null, false) %>
			</select>
		<%end if%>
		月
		<input type="hidden" id="idSelResetUpdDateMonthFrom" name="selResetUpdDateMonthFrom" value="0">
		<% '--- 開始日 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelUpdDateDayFrom" name="selUpdDateDayFrom" class="selNum2" onchange="afGetYoubiUpdDateFrom()">
				<% Call csMakeNumberListStep(1, 31, 1, 2,"", 0, false) %>
			</select>
		<% Else %>
			<select id="idSelUpdDateDayFrom" name="selUpdDateDayFrom" class="selNum2" onchange="afGetYoubiUpdDateFrom()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), null, false) %>
			</select>
		<%end if%>
		日
		<input type="hidden" id="idSelResetUpdDateDayFrom" name="selResetUpdDateDayFrom" value="0">
		<span id="selYoubiUpdDateFrom"></span>&nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
               onclick="csSetCalender('idSelUpdDateYearFrom','idSelUpdDateMonthFrom','idSelUpdDateDayFrom','更新日付From','',afGetYoubiUpdDateFrom,'<%= Clng(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Clng(Left(apStrSysDate,4))%>',10,100);">
	</span>
	<span id="id_UpdDateTo" style>
		&nbsp;～&nbsp;
		<% '--- 終了年 %>
        <%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelUpdDateYearTo" name="selUpdDateYearTo" class="selNum4" onchange="afGetYoubiUpdDateTo()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, "", "", false) %>
			</select>
        <% Else %>
			<select id="idSelUpdDateYearTo" name="selUpdDateYearTo" class="selNum4" onchange="afGetYoubiUpdDateTo()">
				<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, cfZeroFmt(cstr(xYear),4), null, false) %>
			</select>
		<%end if%>
		年
		<input type="hidden" id="idSelResetUpdDateYearTo" name="selResetUpdDateYearTo" value="">
		<% '--- 終了月 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelUpdDateMonthTo" name="selUpdDateMonthTo" class="selNum2" onchange="afGetYoubiUpdDateTo()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, "", 0, false) %>
			</select>
		<% Else %>
			<select id="idSelUpdDateMonthTo" name="selUpdDateMonthTo" class="selNum2" onchange="afGetYoubiUpdDateTo()">
				<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xMonth),2), null, false) %>
			</select>
		<%end if%>
		月
		<input type="hidden" id="idSelResetUpdDateMonthTo" name="selResetUpdDateMonthTo" value="0">
		<% '--- 終了日 %>
		<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
			<select id="idSelUpdDateDayTo" name="selUpdDateDayTo" class="selNum2" onchange="afGetYoubiUpdDateTo()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, "", 0, false) %>
			</select>
		<% Else %>
			<select id="idSelUpdDateDayTo" name="selUpdDateDayTo" class="selNum2" onchange="afGetYoubiUpdDateTo()">
				<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xDay),2), null, false) %>
			</select>
		<%end if%>
		日
		<input type="hidden" id="idSelResetUpdDateDayTo" name="selResetUpdDateDayTo" value="0">
		<span id="selYoubiUpdDateTo"></span>&nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
               onclick="csSetCalender('idSelUpdDateYearTo','idSelUpdDateMonthTo','idSelUpdDateDayTo','更新日付To','',afGetYoubiUpdDateTo,'<%= Clng(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Clng(Left(apStrSysDate,4))%>',10,100);">
	</span>
<%
End Sub
%>

<%
Sub asErrorHTML(vMsgCd)
'************************************************************************
'*  関数名		: Sub asErrorHTML() 
'*  版数		: 001
'*  機能概要	: エラーHTML文作成（検索画面用）
'*  引数		: vMsgCd エラーコード
'*  戻り値		: 無し
'*  備考		:
'*	更新履歴    : Rev 13.3.19  新規作成 by tamura
'************************************************************************
Dim xStrMsg
	

  Select Case vMsgCd
  Case 1
    '「企業マスタより決算月・決算日を取得できませんでした」
    xStrMsg = MSG_INF009
  Case 2
    xStrMsg = "企業マスタ、または、売上基本マスタに必要なデータが存在しません"
  Case 3
    '「更新が終了しました」
    xStrMsg = MSG_INF003
  Case 4
    xStrMsg = "店舗マスタ、または、売上基本マスタに必要なデータが存在しません"    
  Case 5
    xStrMsg = "営業日確定処理が必要なデータは存在しません"
  Case SQL_DATA_NONE
    '「検索データはありませんでした」
    xStrMsg = MSG_INF007
  Case SQL_NG
    '「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
    xStrMsg = MSG_ERR001
  End Select
		
	'HTML作成
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		'Call asHTMLMeisaiError_iPad(xMsg)
		'Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		'Call asHTMLMeisaiError_iPhone(xMsg)
		'Exit Sub
	End If
	'PC
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
    $("#imgSearch").toggle(false);
    $("#imgSearchLayer").hide();
//-->
</script>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="50%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<span class="forMessage"><strong><% =xStrMsg %></strong></span>
	</td>
</tr>
</table>	
<%
End Sub
%>