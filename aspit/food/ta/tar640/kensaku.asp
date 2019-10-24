<!-- kensaku.asp Rev 11.6.15 -->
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
'*  更新履歴　      : Rev 11.6.15 新規作成 by 江崎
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
Dim apintScreenId				'呼出元判別用CD(0:tar640 1:tar641 2:tar642 3:tar643)
Dim apstrPrcID					'起動元ﾌﾟﾛｸﾞﾗﾑ名(tar640:通常 tar641:FCｼﾞｰ tar642:FCｻﾞｰ tar643:SVR)

Dim apstrSysDate				'ｼｽﾃﾑ日付
Dim apstrShimeStartDate			'月度開始日(売上基本ﾏｽﾀ)
Dim apstrShimeEndDate			'月度終了日(売上基本ﾏｽﾀ)
Dim apstrMonth					'対象月度
Dim apintKigyoKbn				'企業区分
Dim apintTenpoKbn				'店舗区分（0：店舗 1:本部）

Dim apstrKikan					'単日/範囲

'-----画面遷移用-----------------------------------------
Dim apintBackFlg
Dim apstrBackURL
Dim apstrSeniMotURL
Dim apintDispCount				'画面表示の遷移回数カウント用
Dim apintCookieCount			'保存cookie特定用
Dim apstrNextSearchExecuteFlg	'次画面での検索実行ﾌﾗｸﾞ

'検索条件引継ぎ
Dim apstrRdoKaiPage
Dim apstrRdoUriage

Dim apstrSelNenF
Dim apstrSelGetuYF
Dim apstrSelGetuMF
Dim apstrSelHiYF
Dim apstrSelHiMF
Dim apstrSelHiDF
Dim apstrSelNenT
Dim apstrSelGetuYT
Dim apstrSelGetuMT
Dim apstrSelHiYT
Dim apstrSelHiMT
Dim apstrSelHiDT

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
'*  更新履歴　  : Rev 11.6.15 新規作成 by 江崎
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
		Call asEditError(2, 0)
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
'*  更新履歴　  : Rev 11.6.15 新規作成 by 江崎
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
		Call asEditError(SQL_NG, 0)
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
'*  更新履歴　  : Rev 11.6.15 新規作成 by 江崎
'************************************************************************
%>
<%

Dim xintYearRangeFrom		'年表示範囲(From)
Dim xintYearRangeTo			'年表示範囲(To)


	xintYearRangeFrom = cint(left(apstrShimeStartDate,4)) - URIAGE_YEARRANGE_PREV
	xintYearRangeTo = cint(left(apstrShimeStartDate,4))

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

%>

<!--検索条件ヘッダ-->
<div id="divKensakuFrame" class="divKensakuFrame">

<form name="frmKensaku" id="idFrmKensaku">

<table width="100%">
<tr><td>
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
		<colgroup>
		<col width="75px" />
		<col width="300px" />
		<col width="75px" />
		<col />
		</colgroup>
		<tr>
<%	'検索条件を設定
	Call asSetSearchItem()%>
<!-- 対象期間 -->
			<td class="common_search_cell_header cell_select_header" rowspan="3">対象期間</td>
			<td class="cell_field cell_select_field">
<%
			'期間選択ラジオボタン
			'	引数1 : 初期選択値(1:単日指定 2:範囲指定)
			Call csDateKikanHtml(CInt(apstrKikan))
%>
			</td>
<!-- 企業名 -->
<%
	call asMakeHTML_Kigyo

	'ｼﾞｰ・ｻﾞｰ以外はここに店舗を表示する
	If (apintScreenId = 0 Or apintScreenId = 3) Then
		call asMakeHTML_Tenpo(6)
	End If
%>
		</tr>
		<tr>
<!-- 対象日 -->
			<td class="cell_field cell_select_field">
			<%
			'期間Fromセレクトボックス
			Call csDateFromHtml(apstrSelNenF, _
								apstrSelGetuYF, apstrSelGetuMF, _
								apstrSelHiYF, apstrSelHiMF, apstrSelHiDF, _
								xintYearRangeTo, xintYearRangeFrom, 200, 100, "対象From")
			%>
			</td>
<%
	'ｼﾞｰ・ｻﾞｰ以外はここに店舗を表示する
	If (apintScreenId = 1 Or apintScreenId = 2) Then
		call asMakeHTML_Tenpo(5)
	End If
%>
		</tr>
		<tr>
			<td class="cell_field">
			<%
			'期間Toセレクトボックス
			Call csDateToHtml(apstrSelNenT, _
							  apstrSelGetuYT, apstrSelGetuMT, _
							  apstrSelHiYT, apstrSelHiMT, apstrSelHiDT, _
							  xintYearRangeTo, xintYearRangeFrom, 200, 100, "対象To")
			%>
			</td>
		</tr>
<%
'本部
	If (apintTenpoKbn = "1") Then
%>
		<tr>
<!-- 改頁条件 -->
			<td class="common_search_cell_header">改頁条件</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoKaiPage" id="rdoKaiPage_1" <% if apstrRdoKaiPage = 1 then %> checked <% end if %>>
				  <label for="rdoKaiPage_1">店舗単位</label>
				<input type="radio" value="2" name="rdoKaiPage" id="rdoKaiPage_2" <% if apstrRdoKaiPage = 2 then %> checked <% end if %>>
				  <label for="rdoKaiPage_2">なし(プレビュー時のみ有効)</label>
			</td>
		</tr>
<%
	End If
%>
		<tr>
<!-- 表示条件 -->
			<td class="common_search_cell_header" rowspan="2">表示条件</td>
			<td class="cell_field">
				<input type="radio" value="1" name="rdoUriage" id="rdoUriage_1" <% if apstrRdoUriage = 1 then %> checked <% end if %>>
				  <label for="rdoUriage_1">純売上（税込）</label>
				<input type="radio" value="2" name="rdoUriage" id="rdoUriage_2" <% if apstrRdoUriage = 2 then %> checked <% end if %>>
				  <label for="rdoUriage_2">純売上（税抜）</label>
				<br>
				<input type="radio" value="3" name="rdoUriage" id="rdoUriage_3" <% if apstrRdoUriage = 3 then %> checked <% end if %>>
				  <label for="rdoUriage_3">総売上（税込）</label>
				<input type="radio" value="4" name="rdoUriage" id="rdoUriage_4" <% if apstrRdoUriage = 4 then %> checked <% end if %>>
				  <label for="rdoUriage_4">総売上（税抜）</label>
			</td>
		</tr>
	</table>

</td></tr>
<tr><td>

<!-- リセットボタン -->
	<table align="right">
		<tr>
			<td>
		<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" align="right" style="cursor:pointer;" alt="入力リセット"
		 onclick="frmKensaku.reset();asjLoadCookie('<%=apintTenpoKbn%>');cfInitDateSelect();">
			</td>
		</tr>
	</table>

</td></tr>
</table>

	<%'共通セレクトボックス用のhidden%>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintScreenId%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrUserID%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrShimeStartDate%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">

	<input type="hidden" value="3" name="rdoDateJyoken" id="rdoDateJyoken">
	<input type="hidden" name="hidKigyoCd" value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidTenpoCd" value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidKigyoKbn" value="<%=apintKigyoKbn%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidKitenbi" value="<%=apstrShimeStartDate%>">
<!-- 検索条件Cookie保存用hidden -->
	<input type="hidden" name="hidRdoDateKikan" value="<%=apstrKikan%>">
	<input type="hidden" name="hidRdoKaiPage" value="<%=apstrRdoKaiPage%>">
	<input type="hidden" name="hidRdoUriage" value="<%=apstrRdoUriage%>">
	<input type="hidden" name="hidSelMeisaiTenpoCd" value="<%=apstrTenpo%>">
	<input type="hidden" name="hidSelMeisaiKigyoCd" value="<%=apstrKigyo%>">
	<input type="hidden" name="hidSelYF" value="<%=apstrSelHiYF%>">
	<input type="hidden" name="hidSelMF" value="<%=apstrSelHiMF%>">
	<input type="hidden" name="hidSelDF" value="<%=apstrSelHiDF%>">
	<input type="hidden" name="hidSelYT" value="<%=apstrSelHiYT%>">
	<input type="hidden" name="hidSelMT" value="<%=apstrSelHiMT%>">
	<input type="hidden" name="hidSelDT" value="<%=apstrSelHiDT%>">
	<input type="hidden" name="hidSelKigyo" value="<%=apstrSelKigyo%>">
	<input type="hidden" name="hidSelTenpo" value="<%=apstrTenpoInit%>">
	<input type="hidden" name="hidNextSearchExecuteFlg" value="<%=apstrNextSearchExecuteFlg%>">
<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">

<%  '画面遷移用hidden項目
	Call csMoveDisp_hiddenHtml(apintDispCount,apintCookieCount,"",apstrBackURL,apstrSeniMotURL,apstrNextSearchExecuteFlg) 
	'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml() %>


</form>
</div>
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
		asjSetDate();

		if(frmKensaku.hidNextSearchExecuteFlg.value == 1){
			asjPrepareExecuteForPageMove();
		}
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
'*  更新履歴　  : Rev 11.6.15 新規作成 by 江崎
'************************************************************************

Dim xKigyoTitle	'企業名ﾀｲﾄﾙ


	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If

  If (apintScreenId = 1 Or apintScreenId = 2) Then%>
		<td width="100px" class="common_search_cell_header"><%=xKigyoTitle%></td>
		<td class="cell_field cell_select_field">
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
Sub asMakeHTML_Tenpo(xRowSpan)
'************************************************************************
'*  関数名      : Sub asMakeHTML_Tenpo() 
'*  版数        : 001
'*  機能概要    : HTML文作成(店舗の配置)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.6.15 新規作成 by 江崎
'************************************************************************

'本部
  If (apintTenpoKbn = "1") Then
%>
	<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" rowspan="<%=xRowSpan%>">店舗名
		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
		<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
		<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
	</td>
	<td class="cell_field cell_select_field" rowspan="5">
		<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="9"></select>
	</td>
	<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="0">
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
<%Else%>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintScreenId, aplngKigyoCd, aplngTenpoCd, apstrUserID, True)%>">
<%End If%>

<%End Sub%>

<%
Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.6.15 新規作成 by 江崎
'*          　  : Rev 11.8.7 画面遷移時店舗名が引き継がれていないバグを修正 by 田坂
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
		Call cfGetCookieDdown(xBackFlg,apintCookieCount,apintDispCount,xKensaku)
		
		xBackURL      = xKensaku("hidSeniMot")		'遷移元URL設定

		'検索実行ﾌﾗｸﾞ
'		apstrNextSearchExecuteFlg = xKensaku("nextSearchExecuteFlg")

		apstrKikan    = xKensaku("rdoDateKikan")	'単日/範囲

		apstrSelNenF  = xKensaku("selFromYear")
		apstrSelGetuYF = xKensaku("selFromYear")
		apstrSelGetuMF = xKensaku("selFromMonth")
		apstrSelHiYF  = xKensaku("selFromYear")
		apstrSelHiMF = xKensaku("selFromMonth")
		apstrSelHiDF   = xKensaku("selFromDay")

		If apstrKikan = 2 Then
			apstrSelNenT  = xKensaku("selToYear")
			apstrSelGetuYT = xKensaku("selToYear")
			apstrSelGetuMT = xKensaku("selToMonth")
			apstrSelHiYT  = xKensaku("selToYear")
			apstrSelHiMT = xKensaku("selToMonth")
			apstrSelHiDT   = xKensaku("selToDay")
		End If
		
		'改頁条件
		if xKensaku("rdoKaiPage") <> "" then
			apstrRdoKaiPage  = xKensaku("rdoKaiPage") 
		else 
			apstrRdoKaiPage  = "1" 
		end if
		
		'売上金額
		if xKensaku("rdoUriage") <> "" then
			apstrRdoUriage  = xKensaku("rdoUriage") 
		else 
			apstrRdoUriage  = "1" 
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
		end if
		
        '抽出対象企業CD
		if xKensaku("MeisaiselKigyo") <> "" then
			apstrKigyo = xKensaku("MeisaiselKigyo")
		end if

		'次画面での検索実行ﾌﾗｸﾞ
		if xKensaku("nextSearchExecuteFlg") <> "" then
			apstrNextSearchExecuteFlg = xKensaku("nextSearchExecuteFlg")
		else
			apstrNextSearchExecuteFlg = ""
		end if
%>
		<!-- 企業セレクトボックス -->
		<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%=xKensaku("KigyoCd")%>">
		<!-- 店舗セレクトボックス -->
		<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=xKensaku("TenpoCd")%>">
<%		
	end if
	
	'初期値設定
	if apstrKikan = "" then	apstrKikan = "2" end if

	If apstrSelNenF = ""   Then apstrSelNenF = DatePart("yyyy", apstrShimeStartDate) End If
	If apstrSelGetuYF = "" Then apstrSelGetuYF = DatePart("yyyy", apstrShimeStartDate) End If
	If apstrSelGetuMF = "" Then apstrSelGetuMF =  Right("0" & DatePart("m", apstrShimeStartDate),2) End If
	If apstrSelHiYF = ""   Then apstrSelHiYF = DatePart("yyyy", apstrShimeStartDate) End If
	If apstrSelHiMF = ""   Then apstrSelHiMF = Right("0" & DatePart("m", apstrShimeStartDate),2) End If
	If apstrSelHiDF = ""   Then apstrSelHiDF = Right("0" & DatePart("d", apstrShimeStartDate),2) End If
	If apstrSelNenT = ""   Then apstrSelNenT = DatePart("yyyy", apstrSysDate) End If
	If apstrSelGetuYT = "" Then apstrSelGetuYT = DatePart("yyyy", apstrSysDate) End If
	If apstrSelGetuMT = "" Then apstrSelGetuMT =  Right("0" & DatePart("m", apstrSysDate),2) End If
	If apstrSelHiYT = ""   Then apstrSelHiYT = DatePart("yyyy", apstrSysDate) End If
	If apstrSelHiMT = ""   Then apstrSelHiMT = Right("0" & DatePart("m", apstrSysDate),2) End If
	If apstrSelHiDT = ""   Then apstrSelHiDT = Right("0" & DatePart("d", apstrSysDate),2) End If

	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotURL)

End Sub
%>
