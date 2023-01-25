<!-- kensaku.asp Rev 12.12.19 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名　: kensaku.asp
'*  機能概要　　: 検索条件を表示
'*  備考　　　　:
'*  更新履歴　　: Rev 12.12.19 新規作成 by 井上
'*             : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************

'変数宣言
'日付変数
Dim apintShimeDay       '締日
Dim apintGatsudoFlag    '月度ﾌﾗｸﾞ
Dim apstrGetudo         '今日の年月度(YYYY/MM)
Dim apstrKitenDay       '基点日

Dim apStrSelYear                '検索条件(年)
Dim apStrSelMonth               '検索条件(月)
Dim apStrSelDate                '検索条件(日)
Dim apstrSelKigyoCsv            '検索条件(企業)
Dim apstrSelTenpoCsv            '検索条件(店舗)

Dim apStrSysDate                'システム日付
Dim apIntDefault_ErrCd          'エラーコード


Function afGetKoguchiSetting()
'************************************************************************
'*  関数名　　	: Function afGetKoguchiSetting() 
'*  機能概要　	: 小口現金基本マスタの設定値を取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: Rev 12.12.19 新規作成  by 井上
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xintShimeD		'締日
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xstrGetsudo
	
	afGetKoguchiSetting = False
	
	'--------------------------------------------
	' 小口現金基本マスタ情報を取得
	'--------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 締日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_小口現金基本 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd

	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKoguchiSetting(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apIntDefault_ErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apIntDefault_ErrCd = 1
			Exit Function
	End Select
		
	'取得情報をセット
	xintShimeD    = cint(cfNullToZero(xarrTempTbl(0,0)))              '締日
	xintGetudoFlg = cint(cfNullToZero(xarrTempTbl(1,0)))              '月度ﾌﾗｸﾞ
	
	'月度を取得
	Call csGetGetudo(cfSetDatetime(), xintShimeD ,xintGetudoFlg, xstrGetsudo)
		
	'共通変数に格納
	apintShimeDay    = xintShimeD
	apintGatsudoFlag = xintGetudoFlg
	apstrGetudo      = xstrGetsudo
	
	'正常終了
	afGetKoguchiSetting = True
	
End Function

Sub asSetSearchCondition()
'************************************************************************
'*  関数名      : Sub asSetSearchCondition()
'*  機能概要    : 検索条件設定
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　　: Rev 12.12.19 新規作成 by 井上
'************************************************************************

  '検索条件(年)
  If Trim(cstr(cfNullToDefault(Request("selMeisaiYear"),""))) = "" Then
	apStrSelYear = Left(apStrSysDate,4)
  Else
    apStrSelYear = Trim(cstr(cfNullToDefault(Request("selMeisaiYear"),"")))
  End If  

  '検索条件(月)
  If Trim(cstr(cfNullToDefault(Request("selMeisaiMonth"),""))) = "" Then
	apStrSelMonth = Mid(apStrSysDate,6,2)
  Else
    apStrSelMonth = Trim(cstr(cfNullToDefault(Request("selMeisaiMonth"),"")))
  End If  

  '検索条件(日)
  If Trim(cstr(cfNullToDefault(Request("selMeisaiDate"),""))) = "" Then
	apStrSelDate = Right(apStrSysDate,2)
  Else
    apStrSelDate = Trim(cstr(cfNullToDefault(Request("selMeisaiDate"),"")))
  End If  

  '検索条件(選択企業)
  If Trim(cstr(cfNullToDefault(Request("selMeisaiKigyoList"),""))) = "" Then
    apstrSelKigyoCsv = "0"
  Else
    apstrSelKigyoCsv = Trim(cstr(cfNullToDefault(Request("selMeisaiKigyoList"),"")))
  End If

  '検索条件(選択店舗)
  If Trim(cstr(cfNullToDefault(Request("selMeisaiTenpoList"),""))) = "" Then
    apstrSelTenpoCsv = "0"
  Else
    apstrSelTenpoCsv = Trim(cstr(cfNullToDefault(Request("selMeisaiTenpoList"),"")))
  End If

End Sub

Sub asMakeKensakuHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuHTML()
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.12.19 新規作成 by 井上
'*           : Rev 22.12.22 V2A9-377 小口現金管理機能のFC対応 by 中間
'************************************************************************
  '検索画面用Javascript作成
  Call asCreateKensakuJavascript()
  
  Dim xIntIdx           'カウンタ
%>
<div id="divKensaku" style="width:450px;height:auto;">
  <div id="divKensakuFrame" class="divKensakuFrame">

  <form id="frmSearch" name="frmSearch" method="post" action="default.asp">
    <table class="tbl_radius">
      <colgroup>
        <col width="100px">
        <col width="340px">
      </colgroup>
      <tr>
        <td class="cell_header">
          入金日
        </td>
        <td class="cell_field cell_select_field">
          <select id="idFromYear" name="selYear" class="selNum5" onchange="asjGetYoubi()">
     <% For xIntIdx = Cint(Left(apStrSysDate,4)) - 2 To Cint(Left(apStrSysDate,4)) + 2 %>
            <option value="<%= xIntIdx %>" <% If xIntIdx = Cint(apStrSelYear) Then Response.Write "selected" %>><%= xIntIdx %></option>
     <% Next %>
          </select>&nbsp;年
          <select id="selMonth" name="selMonth" class="selNum3" onchange="asjGetYoubi()">
     <% For xIntIdx=1 To 12 %>
            <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(apStrSelMonth) Then Response.Write "selected" %>><%= xIntIdx %></option>
     <% Next %>
          </select>&nbsp;月
          <select id="selDate" name="selDate" class="selNum3" onchange="asjGetYoubi()">
     <% For xIntIdx=1 To 31 %>
            <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(apStrSelDate) Then Response.Write "selected"%>><%= xIntIdx %></option>
     <% Next %>
          </select>&nbsp;日
          &nbsp;<label id="selYoubi"></label>
       <% 'カレンダー %>
          &nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idFromYear','selMonth','selDate','入金日','',asjGetYoubi,'<%= Cint(Left(apStrSysDate,4)) - 2 %>','<%= Cint(Left(apStrSysDate,4)) + 2%>',10,100);">
        </td>
      </tr>
      
      <% If CStr(SESSION("PROCID"))  = "TFF120" Then'本部・店舗%>
            <input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= aplngLogonKigyoCd %>">
      <% Else 'ｼﾞｰﾛｸﾞｲﾝ%>
        <tr>
          <td class='cell_header' nowrap>企業名(R)</td>
          <td class='cell_field'>
            <select id="idKigyoSelector" name="selKigyo" class="sel_100per"></select>
            <input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%= apstrSelKigyoCsv %>">
            <input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
          </td>
        </tr>
      <% End If %>

      <% If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外%>
      <tr>
        <td class="cell_header_search TenpoSearchAreaOpener">
          店舗名
          <img src="<%= G_CON_IMG_ICON_SEARCH_GLASS %>" id="imgTenpoSearch" class="img_button TenpoSearchAreaOpener" width="20px" height="20px">
        </td>
        <td class="cell_field tbl_border">
          <select id="idTenpoSelector" name="selTenpoList" class="sel_100per" multiple size="7">
            <input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrSelTenpoCsv %>">
            <input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
          </select>
        </td>
      </tr>
      <%	Else '店舗ﾛｸﾞｲﾝ %>
        <input type="hidden" name="selTenpo" id="idTenpoSelector" value="<%= cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, aplngTenpoCd, apstrLogonUserId, True)%>">
      <%	End If%>

	  <tr>
	    <td>
	    </td>
		<td class="cell_right">
          <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" class="img_button" onclick="document.frmSearch.reset();asjGetYoubi();" alt="入力リセット" style="margin-top:5px;">
		</td>
	  </tr>
    </table>
    
    <% '共通セレクト用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode" name="Select_Common_Mode" value="<%= apintFcMode %>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
    <input type="hidden" id="idSelect_Common_LogonUserId" name="Select_Common_LogonUserId" value="<%= apstrLogonUserId %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun" name="Select_Common_TenpoKubun" value="9">
    <input type="hidden" id="idSelect_Common_KitenDay" name="Select_Common_KitenDay" value="<%= apstrKitenDay %>">
    <input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="frmSearch">
	<input type="hidden" id="idCalender_HideIdName" name="Calender_HideIdName" value="divKensakuMeisai">
	<input type="hidden" id="idSelect_Tenpo_HideIdName" name="Select_Tenpo_HideIdName" value="divKensakuMeisai">
	<% '明細表示時に使用 %>
    <input type="hidden" id="idhidShimeDay"    name="hidShimeDay"    value="<%= apintShimeDay %>">
    <input type="hidden" id="idhidGatsudoFlag" name="hidGatsudoFlag" value="<%= apintGatsudoFlag %>">

    <% 'セッションチェック用hidden項目 %>
    <% Call csSessionCheck_hiddenHtml() %>

  </form>
  </div>
</div>
<%
End Sub
%>