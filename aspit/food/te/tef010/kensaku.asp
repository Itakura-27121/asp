<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名　  : kesaku.asp
'*  機能概要　　　: 曜日別売上割合入力の検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'■変数宣言
' --- 検索条件 ---
Dim apstrTenpoInit			'店舗選択初期値
Dim apstrWeekInit			'曜日選択初期値
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.6.27 新勤怠管理3次フェーズ対応 by 江崎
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
	xSql =     "Select 決算日,月度ﾌﾗｸﾞ" & _
			   " From M_企業 " & _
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
	xGatsudoFlg = cint(xData(1,0))		         '月度ﾌﾗｸﾞ
	
	'初期表示月度を検索
	Call csGetGetudo(xSysDate,xKessanD,xGatsudoFlg,xDefMonth)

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
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************

	'処理フェーズが検索、再計算、または更新の場合、検索条件はRequestパラメータより取得
	If apstrPhase = P_CON_UPDATE Then
		If apintKbn = 1 Then
			apstrTenpoInit = Request("selMeisaiTenpoList")
		End If
	Else
		If apintKbn = 1 Then
			apstrTenpoInit = Request("selTenpoList")
		End If
	End If
	apstrWeekInit = Request("selWeek")
	
End Sub
%>

<%
Sub asMakeSearchHTML()
'************************************************************************
'*  関数名　　: Sub asMakeSearchHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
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
        <colgroup>
	      <col width="100px"  />
	      <col />
	    </colgroup>

	<!-- 店舗名 -->
		<%'本部ログイン時のみ表示 %>
		<% If apintKbn = 1 Then %>
		  <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener">店舗名
			  <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" 
				   class="img_button" width="20px" height="20px">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%=apstrTenpoInit%>">
		        <select id="idTenpoSelector" name='selTenpoList' class='sel_100per' style="display:none;"> 
		        </select>
			</td>
		  </tr>
		<% Else %>
		  <input type="hidden" name="selTenpoList" 
			     value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">  
		<% End If %>

	<!-- 曜日 -->
		  <tr>
		    <td class="cell_header">曜日
		    </td>
			<td class="cell_field">
		        <select name='selWeek' class='selNum2'>
					<option value="2" <%=cfCompareToSelected(apstrWeekInit, "2")%>>月</option>
					<option value="3" <%=cfCompareToSelected(apstrWeekInit, "3")%>>火</option>
					<option value="4" <%=cfCompareToSelected(apstrWeekInit, "4")%>>水</option>
					<option value="5" <%=cfCompareToSelected(apstrWeekInit, "5")%>>木</option>
					<option value="6" <%=cfCompareToSelected(apstrWeekInit, "6")%>>金</option>
					<option value="7" <%=cfCompareToSelected(apstrWeekInit, "7")%>>土</option>
					<option value="1" <%=cfCompareToSelected(apstrWeekInit, "1")%>>日</option>
		        </select>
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
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
%>
<!-- 検索部固有hidden項目 -->
	<input type="hidden" name="hidPhase">

<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKiten%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect"  name="Select_Tenpo_FlagNoSelect" value="0">

	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensaku">

<!-- チェックOK/NGフラグ -->
	<input type="hidden" name="hidInputChkFlg"   value="0">

<%  'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml()
End Sub
%>