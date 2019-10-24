<!--Revision 12.4.27 -->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2012/04/27 Rev 12.4.27 新規作成 by 橋本
'************************************************************************

'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="./kensaku_js.asp"-->
<%
Dim apStrSelNendo				'検索条件(対象年度)
Dim apStrSelGetsudo				'検索条件(対象月度)
Dim apIntRdoJisseki				'検索条件(前年実績)
Dim apIntSelTenpoIdx            '検索条件(店舗セレクトインデックス)
Dim apLngKigyoCd				'検索条件(企業コード)
Dim apIntRdoGenka				'検索条件(原価金額表示区分)
Dim apStrStartDay				'対象年月日の開始日
Dim apStrEndDay					'対象年月日の終了日
Dim apStrDetail					'エラー内容
Dim apStrSysDate				'システム日付
Dim apBlnFcKbnFlg               'FC区分フラグ
Dim apArrTenpoList()			'店舗リスト
Dim apIntTenpoCnt				'店舗リスト数
Dim apStrKessanM				'決算月
Dim apStrKessanD				'決算日
Dim apIntNendoFlg				'年度フラグ
Dim apIntGetsudoFlg				'月度フラグ
Dim apIntDefault_ErrCd			'エラーコード(明細表示時)
Dim apInitErrCd				    '初期表示時エラーコード

Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke()
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql			'SQL
	Dim xCnt			'件数
	Dim xData()			'取得データ

	afGetHiduke = False
		
	'決算月・決算日を抽出
	xSql = "SELECT"
	xSql = xSql & " 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " WHERE 企業CD=" & apLngKigyoCd

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		'エラー
		apInitErrCd = SQL_NG
		apStrDetail = "afGetHiduke(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'検索データ無し
		apInitErrCd = 1
		Exit function
	End Select

	apStrKessanM    = xData(0,0)
	apStrKessanD    = xData(1,0)
	apIntNendoFlg   = xData(2,0)
	apIntGetsudoFlg = xData(3,0)
	
	'月度開始日
	If apStrSelGetsudo = "" Then
		Call csGetGetudo(apStrSysDate, apStrKessanD ,apIntGetsudoFlg, apStrSelGetsudo)
		Call csGetGetudoDate(apStrSelGetsudo, apStrKessanD, apIntGetsudoFlg, apStrStartDay, apStrEndDay)
	Else
		Call csGetGetudoDate(apStrSelNendo & "/" & apStrSelGetsudo, apStrKessanD, apIntGetsudoFlg, apStrStartDay, apStrEndDay)	
	End If
	
	afGetHiduke = True

End Function

Function afGetHidukeFC()
'************************************************************************
'*  関数名　　	: afGetHidukeFC() 
'*  機能概要　	: 決算日取得(FCジー)
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功,False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2011/08/25 新規作成 by 橋本
'************************************************************************
	Dim xSql			'SQL文字列
	Dim xCnt			'件数
	Dim xData()			'データ
	
	afGetHidukeFC = False
  
	'SQL文作成
	xSql = "SELECT TOP(1) 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD = " & Session("Wk_ComCd") & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD = FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正"
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD"
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付"

	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
	Case SQL_NG
		apInitErrCd = SQL_NG
		apStrDetail = "afGetHidukeFC(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
		Exit Function
	Case SQL_DATA_NONE
		apInitErrCd = 1
		Exit Function
	End Select

	apStrKessanM    = xData(0,0)
	apStrKessanD    = xData(1,0)
	apIntNendoFlg   = xData(2,0)
	apIntGetsudoFlg = xData(3,0)
  
	'月度を検索
	If apStrSelGetsudo = "" Then
		Call csGetGetudo(apStrSysDate,apStrKessanD,apIntGetsudoFlg,apStrSelGetsudo)
		Call csGetGetudoDate(apStrSelGetsudo, apStrKessanD, apIntGetsudoFlg, apStrStartDay, apStrEndDay)
	Else
		Call csGetGetudoDate(apStrSelNendo & "/" & apStrSelGetsudo, apStrKessanD, apIntGetsudoFlg, apStrStartDay, apStrEndDay)
	End If
  afGetHidukeFC = True
	
End Function

Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo() 
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xSql			'SQL
	Dim xCnt			'件数
	Dim xEndDate		'月度終了日
	Dim xIdx
  
	afGetTenpo = False
	
	'店舗データ
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " M_店舗.企業CD, M_店舗.店舗CD, 表示順, M_店舗.FC区分"
	xSql = xSql & " FROM ("
	xSql = xSql & "SELECT 表示企業CD AS 企業CD"
	xSql = xSql & "     , 表示店舗CD AS 店舗CD"
	xSql = xSql & "     , 表示順"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName(CInt(Right(Session("PROCID"),1)))
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & Session("Wk_ComCd")
	xSql = xSql & "   AND 表示店舗区分 = 0"
	If  Right(SESSION("PROCID"),1) = "0" Then
		xSql = xSql & "   AND 表示企業CD = " & apLngKigyoCd
	End If
	If CStr(apStrStartDay) <> "" Then
		xSql = xSql & "   AND 表示切替日 >= '" & apStrStartDay & "'"
	End If
	xSql = xSql & " ) AS WK_選択店舗"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & "  ON M_店舗.企業CD = WK_選択店舗.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD"
	If  Right(SESSION("PROCID"),1) = "0" Then
	xSql = xSql & " WHERE WK_選択店舗.企業CD = " & apLngKigyoCd
	End If
	
	Select Case cfMkArraySearchData(xSql,xCnt,apArrTenpoList,False)
	Case SQL_NG
		'エラー
		apInitErrCd = SQL_NG
		apStrDetail = "afGetTenpo(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'検索データ無し
		apInitErrCd = 2
		Exit function
	End Select
	
	'取得店舗数のセット
	apIntTenpoCnt = Ubound(apArrTenpoList,2)
	
	If apBlnFcKbnFlg = "" Then
		'FCフラグ区分の初期化
		apBlnFcKbnFlg = False
	
		For xIdx = 0 To apIntTenpoCnt
			If Cstr(apArrTenpoList(3,xIdx)) =  "1" Then
				apBlnFcKbnFlg = True
				Exit For
			End If
		Next
	End If
	
	afGetTenpo = True
	
End Function

Sub asMakeKensakuHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuHTML()
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'************************************************************************
	Dim xIdx
%>
<br>

<div id="divKensaku" class="divKensakuFrame"
     style="width:450px;height:auto;display:<% If Request("hidExeFlg") <> "" Then Response.Write("none") Else Response.Write("block") End If %>;">
<form id="idFrmSearch" name="frmSearch" method="post" action="default.asp">
	<table class="tbl_radius">
		<colgroup>
			<col width="150px">
			<col width="350px">
		</colgroup>
		<tr>
			<td class="common_search_cell_header">
			対象年月
			</td>
			<td class="cell_field cell_select_field">
			<% '管理者ログイン時
			   If CStr(Session("ComType")) = CON_ASPIT Then %>
				<input type="text" id="idFromYear" name="selYear" class="txtNum4" maxlength="4" value="<%= apStrSelNendo %>">
			<% Else %>
				<select id="idFromYear" name="selYear" class="selNum5">
					<option value="<%= CInt(Left(apstrSysDate,4)) %>"<% If CInt(apStrSelNendo) = CStr(Left(apstrSysDate,4)) Then Respose.Write("selected") End If %>><%= CInt(Left(apstrSysDate,4)) %>
					</option>
					<option value="<%= CInt(Left(apstrSysDate,4)) + 1 %>"<% If CInt(apStrSelNendo) = CInt(Left(apstrSysDate,4)) + 1 Then Response.Write("selected") End If %>><%= CInt(Left(apstrSysDate,4)) + 1 %>
					</option>
				</select>
			<% End If %>
				&nbsp;年
				<select id="selMonth" name="selMonth" class="selNum3">
				<% For xIdx=1 To 12 %>
					<option value="<%= Right("00" & xIdx, 2) %>" <% If Cstr(Right("00" & xIdx, 2)) = Cstr(Right("00" & apStrSelGetsudo, 2)) Then Response.Write("selected") End If %>>
					<%= xIdx %>
					</option>
				<% Next %>
				</select>
				&nbsp;月度
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
			前年実績
			</td>
			<td class="cell_field">
				<label for="idRdoJisseki1">
				<input type="radio" id="idRdoJisseki1" name="rdoJisseki"
				       value="1" <% If apIntRdoJisseki = 1 Then Response.Write("checked") End If %>>同日
				</label>
				<label for="idRdoJisseki2">
				<input type="radio" id="idRdoJisseki2" name="rdoJisseki"
				       value="2" <% If apIntRdoJisseki = 2 Then Response.Write("checked") End If %>>同曜日
				</label>
			</td>
		</tr>
		<% If SESSION("PROCID") = "TAF951" Then %>
		<tr>
			<td class="common_search_cell_header">
			企業名(R)
			</td>
			<td class="cell_field cell_select_field">
				<select id="idKigyoSelector" name="selKigyoList" class="sel_100per">
				</select>
				<input type="hidden" id="idSelect_Kigyo_InitValue"     name="Select_Kigyo_InitValue"    value="<%= apLngKigyoCd %>">
				<input type="hidden" id="idSelect_Kigyo_FlagNoSelect"  name="Select_Kigyo_FlagNoSelect" value="0">
			</td>
		</tr>
		<% End If
		   '店舗ログイン時は表示しない 
		   If CStr(Session("wk_ComType")) <> CON_TENPO Then %>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener">
			店舗名
			<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS %>" id="imgTenpoSearch" 
                 class="img_button TenpoSearchAreaOpener" width="20px" height="20px">
			</td>
			<td class="cell_field cell_select_field">
				<select id="idTenpoSelector" name="selTenpoList" class="sel_100per" onchange="asjChangeGenkaKingakuKbn(this.value)">
				</select>
				<input type="hidden" id="idSelect_Tenpo_InitValue"     name="Select_Tenpo_InitValue"    value="<%= apIntSelTenpoIdx %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect"  name="Select_Tenpo_FlagNoSelect" value="0">
			</td>
		</tr>
		<% End If
		   If (Cstr(SESSION("wk_ComType")) <> CON_TENPO And apBlnFcKbnFlg And SESSION("PROCID") = "TAF950") Then 
		   %>
		<tr>
			<td class="common_search_cell_header">
			原価金額表示区分
			</td>
			<td class="cell_field">
				<label for="idRdoGenka0">
					<input type="radio" id="idRdoGenka0" name="rdoGenka"
				           value="0" <% If apIntRdoGenka = 0 Then Response.Write("checked") End If %>>本部仕入金額
				</label>
				<label for="idRdoGenka1">
					<input type="radio" id="idRdoGenka1" name="rdoGenka"
				           value="1" <% If apIntRdoGenka = 1 Then Response.Write("checked") End If %>>店舗仕入金額
				</label>
			</td>
		</tr>
		<% End If %>
	</table>
	<br>
	<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" style="cursor:pointer;float:right;" alt="入力リセット"
	     onclick="asjReset();">
	<br>
	<% For xIdx = 0 To apIntTenpoCnt %>
	<input type="hidden" id="idHidTenpoList<%=xIdx%>" value="<%=apArrTenpoList(2,xIdx)%>:<%=apArrTenpoList(3,xIdx)%>:<%=apArrTenpoList(1,xIdx)%>">
	<% Next %>
	<input type="hidden" id="idHidSearchFlg"    name="hidExeFlg"     value="0">
	<input type="hidden" id="idHidSelTenpoName" name="hidSelTenpoName">
	<input type="hidden" id="idHidSelKigyoName" name="hidSelKigyoName">
	<input type="hidden" id="idHidJissekiTxt"   name="hidJissekiTxt">
	<input type="hidden" name="hidSelTenpoCd">
	<input type="hidden" id="idHidFcKbnFlg"     name="hidFcKbnFlg"   value="<%= apBlnFcKbnFlg %>">
	<input type="hidden" id="idHidNendoFlg"     name="hidNendoFlg"   value="<%= apIntNendoFlg %>">
	<input type="hidden" id="idHidGetsudoFlg"   name="hidGetsudoFlg" value="<%= apIntGetsudoFlg %>">
	<input type="hidden" id="idHidKessanM"      name="hidKessanM"    value="<%= apStrKessanM %>">
	<input type="hidden" id="idHidKessanD"      name="hidKessanD"    value="<%= apStrKessanD %>">
	<input type="hidden" id="idHidStartDay"     name="hidStartDay"   value="<%= apStrStartDay %>">
	<input type="hidden" id="idHidEndDay"       name="hidEndDay"     value="<%= apStrEndDay %>">
	
	<% 'リセット用hidden項目 %>
	<input type="hidden" id="idHidResetYear"    name="hidResetYear"  value="<%= Request("hidResetYear") %>">
	<input type="hidden" id="idHidResetMonth"   name="hidResetMonth" value="<%= Request("hidResetMonth") %>">
    <% '共通セレクト用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= CInt(Right(SESSION("PROCID"),1))%>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= SESSION("Wk_ComCD") %>">
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= SESSION("LOGONID") %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apStrStartDay%>">
    <input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="frmSearch">
    <% 'セッションチェック用hidden項目 %>
    <% Call csSessionCheck_hiddenHtml() %>
</form>
</div>
<%
End Sub
%>
