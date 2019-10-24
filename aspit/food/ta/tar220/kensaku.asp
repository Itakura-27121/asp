<!-- kensaku.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　      : Rev 11.6.17 新規作成 by 江崎
'*                  : Rev 18.1.31  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) 誤記訂正 by tamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

'************************************************************************
' 変数宣言
'************************************************************************
Dim apstrUserID					'ﾕｰｻﾞｰID
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apintScreenId				'呼出元判別用CD(0:tar220 1:tar221 2:tar222 3:tar223)
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar220:通常 tar221:FCｼﾞｰ tar222:FCｻﾞｰ tar223:SVR)

Dim apstrSysDate				'ｼｽﾃﾑ日付
Dim apstrShimeStartDate			'月度開始日(売上基本ﾏｽﾀ)
Dim apstrShimeEndDate			'月度終了日(売上基本ﾏｽﾀ)
Dim apstrMonth					'対象月度
Dim apintKigyoKbn				'企業区分
Dim apintTenpoKbn				'店舗区分（0：店舗 1:本部）

'-----画面遷移用-----------------------------------------
Dim apintBackFlg
Dim apstrBackURL
Dim apstrSeniMotURL
Dim apintDispCount				'画面表示の遷移回数カウント用
Dim apintCookieCount			'保存cookie特定用
Dim apstrNextSearchExecuteFlg	'次画面での検索実行ﾌﾗｸﾞ

'検索条件引継ぎ
Dim apstrRdoUriage
Dim apstrRdoOutputContent

Dim apstrSelGetuY
Dim apstrSelGetuM

Dim apstrTenpo					'抽出対象店舗CD
Dim apstrKigyo                  '抽出対象企業CD
Dim apstrTenpoInit
Dim apstrSelKigyo


%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	
	aplngKigyoCd		= Session("wk_ComCD")
	aplngTenpoCd		= Session("wk_BrcCD")
	apintKigyoKbn		= Session("wk_ComType")
	apintScreenId		= Cint(Right(SESSION("PROCID"),1))
	apstrPrcID		    = LCase(SESSION("PROCID"))
	apstrUserID			= Session("LogonId")
	apstrBackURL		= "../" & apstrPrcID & "/default.asp"

	apstrSysDate		= Left(cfSetDatetime(),10)
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call asEditError(SQL_NG, 0)
		Exit Sub
	End If
	
	'店舗区分を判定
	if Cstr(Session("wk_ComType")) = "4" then
		apintTenpoKbn = 0
	else
		apintTenpoKbn = 1
	end if

	'月度開始日を取得
	If Not afGetGatudo() Then Exit Sub

	'店舗リスト用ワーク作成
	If Not cfCheckSelectBoxMaster(apintScreenId, aplngKigyoCd, apstrUserID, False) Then
		Call asEditError(SQL_NG, 0)
		Exit Sub	
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintScreenId, aplngKigyoCd, apstrUserID, 0, apstrShimeStartDate, False) Then
		Call asEditError(SQL_NG, 0)
		Exit Sub	
	End If

	'DB接続解除
	Call cfCloseDatabase()
	
	'HTML作成
	call asMakeHTML_Kensaku

End Sub
%>

<%
function afGetGatudo()
'************************************************************************
'*  関数名      : function afGetGatudo() 
'*  版数        : 001
'*  機能概要    : 月度開始日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.6.17 新規作成 by 江崎
'************************************************************************
	Dim xintKensu				'件数
	Dim xstrSql					'SQL文字列
	Dim xstrData()				'決算ﾃﾞｰﾀ
	
	'決算日・月度ﾌﾗｸﾞ取得
	xstrSql = ""
	xstrSql = xstrSql & " SELECT M_企業.決算日,"
	xstrSql = xstrSql & "        M_企業.月度ﾌﾗｸﾞ"
	xstrSql = xstrSql & " FROM   M_企業"
	xstrSql = xstrSql & " WHERE  M_企業.企業CD = " & aplngKigyoCd


	Select Case cfMkArraySearchData(xstrSql,xintKensu,xstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetGatudo(kensaku.asp):" & err.Description & "【SQL】" & xstrSql, "Error",Session("PROCID"))
		Call asEditError(1, 0)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		Call asEditError(SQL_DATA_NONE, 0)
		exit function
	case SQL_SUCCESS
	end select
		
	call csGetGetudo(apstrSysDate,xstrData(0,0),xstrData(1,0),apstrMonth)								'対象月度取得
	call csGetGetudoDate(apstrMonth,xstrData(0,0),xstrData(1,0),apstrShimeStartDate,apstrShimeEndDate)	'対象日取得

	afGetGatudo = true

End function
%>

<%
Sub asMakeHTML_Kensaku()
'************************************************************************
'*  関数名      : Sub asMakeHTML_Kensaku() 
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.6.17 新規作成 by 江崎
'*              : Rev 18.1.31  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) 誤記訂正 by tamura
'************************************************************************
%>
<%

Dim xintYearRangeFrom		'年表示範囲(From)
Dim xintYearRangeTo			'年表示範囲(To)
Dim apintIndex


	xintYearRangeFrom = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE_PREV
	xintYearRangeTo = cint(left(apstrSysDate,4))

	'売り上げ用のJavaScript関数読み込み
	Call csIncludeCommonJavascript_Ta()
	'店舗セレクトボックス使用JavaScript関数読み込み
	Call csIncludeTenpoSelectHeader()
	'店舗検索レイヤー使用JavaScript関数読み込み
	Call csIncludeTenpoSearchHeader()
	'企業セレクトボックス使用JavaScript関数読み込み
	Call csIncludeKigyoSelectHeader()
	'個別JavaScript読み込み
	Call asCreateJavascript_kensaku

	'検索条件を設定
	Call asSetSearchItem()	

%>

<form action="default.asp" name="frmKensaku" id="idFrmKensaku" onsubmit="return false" target="_self">

<!--検索条件ヘッダ-->
<div class="divKensakuFrame">

<table width="100%">
<tr><td>

<%'共通セレクトボックス用のhidden%>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintScreenId%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrUserID%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrShimeStartDate%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">

	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
		<colgroup>
		<col width="100px" />
		<col />
		</colgroup>
		<tr>
<!-- 対象期間 -->
			<td class="common_search_cell_header">対象年月</td>
			<td class="cell_field">
				<%'管理者ログインの場合はテキスト表示%>
				<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then%>
					<input type="text" id="idTaisyo_Year" name="selTaisyo_Year"
					 class="txtNum4" maxlength="4" value="<%=apstrSelGetuY%>">
				<%Else%>
					<select size="1" name="selTaisyo_Year" id="idTaisyo_Year" style="HEIGHT: 20px;">
					<%  for apintIndex = xintYearRangeFrom to xintYearRangeTo %>
						<option value="<% = apintIndex %>"><%=apintIndex%></option>
					<%	next %>	
					</select>
				<%End If%>
				&nbsp;年&nbsp;
				<select name="selTaisyo_Month" id="idTaisyo_Month" size="1" style="HEIGHT: 20px;">
				<%	for apintIndex = 1 to 12 %>
					<option value="<% = right("00" & apintIndex,2) %>"><%=apintIndex%></option>
				<%	next %>
				</select>&nbsp;月度&nbsp;
			</td>
		</tr>
		<tr>
<!-- 表示条件 -->
			<td class="common_search_cell_header">表示条件</td>
			<td class="cell_field" nowrap>
				<input type="radio" value="1" name="rdoUriage" id="rdoUriage_1" <% if apstrRdoUriage = 1 then %> checked <% end if %>>
				  <label for="rdoUriage_1">純売上（税込）</label>
				<input type="radio" value="2" name="rdoUriage" id="rdoUriage_2" <% if apstrRdoUriage = 2 then %> checked <% end if %>>
				  <label for="rdoUriage_2">純売上（税抜）</label>
				<input type="radio" value="3" name="rdoUriage" id="rdoUriage_3" <% if apstrRdoUriage = 3 then %> checked <% end if %>>
				  <label for="rdoUriage_3">総売上（税込）</label>
				<input type="radio" value="4" name="rdoUriage" id="rdoUriage_4" <% if apstrRdoUriage = 4 then %> checked <% end if %>>
				  <label for="rdoUriage_4">総売上（税抜）</label>

			</td>
		</tr>
<%
	'企業表示
	call asMakeHTML_Kigyo

'本部
  If (apintTenpoKbn = "1") Then
%>
		<tr>
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" style="height:110px;">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
				<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
				<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
			</td>
			<td class="cell_field cell_select_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="7"></select>
			</td>
			<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=apstrTenpoInit%>">
		</tr>
		<tr>
<!-- 出力内容 -->
			<td class="common_search_cell_header">出力内容</td>
			<td class="cell_field">
				<input type="radio" value="0" name="rdoOutputContent" id="rdoOutputContent_1" <% if apstrRdoOutputContent = 0 then %> checked <% end if %>>
				  <label for="rdoOutputContent_1">店舗明細</label>
				<input type="radio" value="1" name="rdoOutputContent" id="rdoOutputContent_2" <% if apstrRdoOutputContent = 1 then %> checked <% end if %>>
				  <label for="rdoOutputContent_2">総合計</label>
				<input type="radio" value="2" name="rdoOutputContent" id="rdoOutputContent_3" <% if apstrRdoOutputContent = 2 then %> checked <% end if %>>
				  <label for="rdoOutputContent_3">店舗明細＋総合計</label>
			</td>
		</tr>
<%Else%>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintScreenId, aplngKigyoCd, aplngTenpoCd, apstrUserID, True)%>">
	<input type="hidden" name="rdoOutputContent" value="1">
<%End If%>
	</table>

</td></tr>
<tr><td>

<!-- リセットボタン -->
	<table style="width:100%;">
		<tr>
		<td>
		<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" align="right" style="cursor:pointer;" alt="入力リセット"
		 onclick="frmKensaku.reset();asjLoadCookie('<%=apintTenpoKbn%>');asjGetDispDate('<%=apstrSelGetuY%>','<%=apstrSelGetuM%>');">
		</td>
		</tr>
	</table>

</td></tr>
</table>

</div>
	<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidTenpoCd" value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidKigyoKbn" value="<%=apintKigyoKbn%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidKitenbi" value="<%=apstrShimeStartDate%>">
<!-- 検索条件Cookie保存用hidden -->
	<input type="hidden" name="hidRdoUriage" value="<%=apstrRdoUriage%>">
	<input type="hidden" name="hidRdoOutputContent" value="<%=apstrRdoOutputContent%>">
	<input type="hidden" name="hidSelMeisaiTenpoCd" value="<%=apstrTenpo%>">
	<input type="hidden" name="hidSelMeisaiKigyoCd" value="<%=apstrKigyo%>">
	<input type="hidden" name="hidSelY" value="<%=apstrSelGetuY%>">
	<input type="hidden" name="hidSelM" value="<%=apstrSelGetuM%>">
	<input type="hidden" name="hidSelD">
	<input type="hidden" name="hidSelKigyo" value="<%=apstrSelKigyo%>">
	<input type="hidden" name="hidSelTenpo" value="<%=apstrTenpoInit%>">
	<input type="hidden" name="hidNextSearchExecuteFlg" value="<%=apstrNextSearchExecuteFlg%>">
	<input type="hidden" name="hidSelMeisaiDiffKessan">
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">

<%  '画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,"",apstrBackURL,apstrSeniMotURL,apstrNextSearchExecuteFlg) 
	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml() %>
</form>

<%
	'店舗検索レイヤー使用
	Call csCreateTenpoSearchHtml()


	'遷移してきた場合は、初期設定値のロードを行わない
	If request("hidDispCount") = "" Then
%>
	<script Language="JavaScript">
	<!--
		asjLoadCookie('<%=apintTenpoKbn%>');
	-->
	</script>
<%
	End If
%>
	<script Language="JavaScript">
	<!--
		asjGetDispDate('<%=apstrSelGetuY%>','<%=apstrSelGetuM%>')
	-->
	</script>
<%
End Sub
%>

<%
Sub asMakeHTML_Kigyo()
'************************************************************************
'*  関数名      : Sub asMakeHTML_Kigyo() 
'*  版数        : 001
'*  機能概要    : HTML文作成(企業の配置)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.6.17 新規作成 by 江崎
'************************************************************************

Dim xKigyoTitle	'企業名ﾀｲﾄﾙ


	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If

  If (apintScreenId = 1 Or apintScreenId = 2) Then%>
		<td class="common_search_cell_header"><%=xKigyoTitle%></td>
		<td class="cell_field cell_select_field">
            <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per" align="left">
			</select>
		</td>
<%ElseIf Cstr(apintScreenId) = "3" Then%>
		<input type="hidden" name="selKigyoList" value="0">
<%Else%>
		<input type="hidden" name="selKigyoList" value="<%= aplngKigyoCd%>" />
<%End If%>
<%
End Sub
%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.6.17 新規作成 by 江崎
'************************************************************************
Dim xKensaku
Dim xBackFlg    '戻り判定ﾌﾗｸﾞ
Dim xBackURL    '戻りURL

	'遷移回数取得
	Call cfMoveCount(apintCookieCount,apintDispCount)
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	xBackURL = ""
	
	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookie取得関数の実行
		Call cfGetCookieDdown(apintBackFlg,apintCookieCount,apintDispCount,xKensaku)
		
		xBackURL      = xKensaku("hidSeniMot")		'遷移元URL設定

		apstrSelGetuY = xKensaku("selFromYear")
		apstrSelGetuM = xKensaku("selFromMonth")
		
		'売上金額
		if xKensaku("rdoUriage") <> "" then
			apstrRdoUriage  = xKensaku("rdoUriage") 
		else 
			apstrRdoUriage  = "1" 
		end if

		'出力内容
		if xKensaku("rdoShuturyoku") <> "" then
			apstrRdoOutputContent  = xKensaku("rdoShuturyoku") 
		else 
			apstrRdoOutputContent  = "2" 
		end if
		
		'選択企業CD
		if xKensaku("KigyoCd") <> "" then
			apstrSelKigyo = xKensaku("KigyoCd")
		end if

		'本部ログイン時のみ設定
		if apintTenpoKbn = 1 then
			apstrTenpoInit  = xKensaku("TenpoCd")  '店舗ﾘｽﾄ
			if apstrTenpoInit = "" then
				apstrTenpoInit = "0"
			end if
		end if
		
		'抽出対象店舗CD
		if xKensaku("MeisaiselTenpo") <> "" then
			apstrTenpo = xKensaku("MeisaiselTenpo")
			if apstrTenpo = 99999 then
				apstrTenpo = 9999
			end if
		end if
		
        '抽出対象企業CD
		if xKensaku("MeisaiselKigyo") <> "" then
			apstrKigyo = xKensaku("MeisaiselKigyo")
			if Cstr(apstrKigyo) = "99999999" then
				apstrKigyo = 999999999
			end if
		end if

		'次画面での検索実行ﾌﾗｸﾞ
		if xKensaku("nextSearchExecuteFlg") <> "" then
			apstrNextSearchExecuteFlg = xKensaku("nextSearchExecuteFlg")
		else
			apstrNextSearchExecuteFlg = ""
		end if
		

	end if
	
	'初期値設定
	If apstrSelGetuY = "" Then apstrSelGetuY = DatePart("yyyy", apstrShimeStartDate) End If
	If apstrSelGetuM = "" Then apstrSelGetuM =  Right(apstrMonth,2) End If


	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotURL)

End Sub
%>

