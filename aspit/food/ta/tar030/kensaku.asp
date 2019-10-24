<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名: kensaku.asp
'*  機能概要　: 検索画面
'*  備考　　　:
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
	'■ 定数宣言
	CONST CON_TENPO_KBN_TENPO = 0

	'■ 変数宣言
	Dim aplngLogonKigyoCd	'ログオン企業CD
	Dim aplngTenpoCd		'店舗ｺｰﾄﾞ
	Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
	Dim apstrLogonUserId	'ログオンユーザID
	Dim apstrSysDate		'ｼｽﾃﾑ日付
	Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
	'店舗データ
	Dim apstrTenpoDataTbl()	'店舗保存配列
	Dim apstrTenpoDataCnt	'店舗保存配列・件数
	Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	'企業設定値
	Dim apstrKitenDay		'基点日
	Dim apstrDefYear		'初期表示年度
	Dim apstrDefMonth		'初期表示年月度
	Dim apstrDefDay			'初期表示年月日
' Add -S- Rev 13.2.27
	Dim apintToraCorpFlg	'虎Corpのフラグ(0:OFF/1:ON)
	Dim apintErrCd
' Add -E- Rev 13.2.27

'ﾄﾞﾘﾙﾀﾞｳﾝ用項目
Dim apstrCookieCount
Dim apstrDispCount
Dim apstrSeniMotoURL
Dim apstrBackURL                '自画面URL
Dim apintKensakuFlg				'検索実行ﾌﾗｸﾞ(0:検索しない/1:検索実行する)

'************************************************************************
'*	関数名	  : asMakehtml_Kensaku 
'*	機能概要  : Html作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
Sub asMakehtml_Kensaku(vToraCorpFlg)

' Add -S- Rev 13.2.27
	apintToraCorpFlg = vToraCorpFlg	' 虎Corpのフラグをセット
' Add -E- Rev 13.2.27

	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate	  = Left(cfSetDatetime(), 10)
    apintTenpoKbn	  = Session("Wk_ComType")
' Upd -S- Rev 13.2.27
'	apintFcMode       = CInt(Right(Session("PROCID"),1))
	If CInt(Right(Session("PROCID"),1)) = 5 Or CInt(Right(Session("PROCID"),1)) = 8 Then
		apintFcMode       = CInt(Right(Session("PROCID"),1)) - 5
	Else
		apintFcMode       = CInt(Right(Session("PROCID"),1))
	End If
' Upd -E- Rev 13.2.27
	apstrLogonUserId  = Session("LOGONID")
	
	'検索条件の日付ﾃﾞｰﾀ取得
	If Not afGetHiduke() Then
' Add -S- Rev 13.2.27
		apintErrCd = 1
' Add -E- Rev 13.2.27
		Call asErrorHTML
		Exit Sub
	End If
	
	'【！必須！】HTML表示前の処理の最初に以下関数を必ず呼び出してください
	'■店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, True) Then
' Add -S- Rev 13.2.27
		apintErrCd = 2
		Call asErrorHTML
' Add -E- Rev 13.2.27
		Exit Sub	
	End If
	
	'【任意】企業リストの存在チェック
' Upd -S- Rev 13.2.27
'	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, True) Then
	If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, CON_TENPO_KBN_TENPO, apstrKitenDay, True) Then
' Upd -E- Rev 13.2.27
		'企業リストが存在しません ⇒ エラー画面表示！？
'		Response.End()
' Add -S- Rev 13.2.27
		apintErrCd = 3
		Call asErrorHTML
		Exit Sub
' Add -E- Rev 13.2.27
	End If
	'【任意】店舗リストの存在チェック
' Upd -S- Rev 13.2.27
'	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, True) Then
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, CON_TENPO_KBN_TENPO, apstrKitenDay, True) Then
' Upd -E- Rev 13.2.27
		'店舗リストが存在しません ⇒ エラー画面表示！？
'		Response.End()
' Add -S- Rev 13.2.27
		apintErrCd = 2
		Call asErrorHTML
		Exit Sub
' Add -E- Rev 13.2.27
	End If

	'検索条件を設定
	apstrBackURL = "../" & SESSION("PROCID") & "/default.asp"

	Call asSetSearchItem()

%>
<div style="width:800px;">
<div id="divKensaku" class="divKensakuFrame">
	<form name="frmKensaku" id="idFrmKensaku" action="../<%=SESSION("PROCID")%>/default.asp" target="_self">

	<table width="100%">
	<tr><td>

	    <table width="100%">
	        <tr>
		        <td class="common_search_cell_header" rowspan="3" width="70px">
			        対象条件
		        </td>
        		<td class="sub_cell_field">
        			<input type="radio" name="rdoJikan" id="rdoJikan_1" value="1">
        			<label for="rdoJikan_1">来店時間</label>
        			<input type="radio" name="rdoJikan" id="rdoJikan_2" value="2" checked>
        			<label for="rdoJikan_2">精算時間</label>
        		</td>
				<% select case Session("PROCID") 
' Upd -S- Rev 13.2.27
'				   case P_CON_PROGRAM_ID_HONBU,P_CON_PROGRAM_ID_SVR
				   case P_CON_PROGRAM_ID_HONBU,P_CON_PROGRAM_ID_SVR,P_CON_PROGRAM_ID_HONBU_TORA,P_CON_PROGRAM_ID_SVR_TORA
' Upd -E- Rev 13.2.27
				%>
<!-- 出力店舗 -->
					<%Call asMakeTenpoSelector(6,11)%>
				<% case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR 'FCｼﾞｰFCｻﾞｰ %>
<!-- 企業名 -->
					<% select case Session("PROCID")%> 
						<% case P_CON_PROGRAM_ID_SEE 'FCｼﾞｰ %>
							<td class='common_search_cell_header'>企業名(R)</td>
						<% case P_CON_PROGRAM_ID_SOR 'FCｻﾞｰ %>
							<td class='common_search_cell_header'>企業名(E)</td>
					<% end select %>
					<td class='cell_field'>
					  <select id="idKigyoSelector" name="selKigyoList" class="sel_100per" style="display:none;"></select>
					</td>
				<% end select %>
	        </tr>
	        <tr>
<!-- 客数順・金額順・時間順 -->
        		<td class="sub_cell_field">
        			<input type="radio" name="rdoSortOrder" id="rdoSortOrder_1" value="1">
        			<label for="rdoSortOrder_1">客数順</label>
        			<input type="radio" name="rdoSortOrder" id="rdoSortOrder_2" value="2">
        			<label for="rdoSortOrder_2">金額順</label>
        			<input type="radio" name="rdoSortOrder" id="rdoSortOrder_3" value="3" checked>
        			<label for="rdoSortOrder_3">時間順</label>
        		</td>
<!-- 出力店舗 -->
				<% select case Session("PROCID") 
				   case P_CON_PROGRAM_ID_SEE,P_CON_PROGRAM_ID_SOR
				%>
					<%Call asMakeTenpoSelector(5,9)%>
				<% end select %>
	        </tr>
	        <tr>
<!-- 年度・月度・日 -->
		        <td class="cell_field cell_select_field">
			        <%
			        '条件選択ラジオボタン
			        '	引数1 : 初期選択値(1:年度 2:月度 3:日)
			        %>
			        <%Call csDateJyokenHtml(3)%>
		        </td>
	        </tr>
	        <tr>
		        <td class="common_search_cell_header" rowspan="3" width="70px">
			        対象期間
		        </td>
<!-- 単日指定・範囲指定 -->
		        <td class="cell_field cell_select_field" width="310px">
			        <%
			        '期間選択ラジオボタン
			        '	引数1 : 初期選択値(1:単日指定 2:範囲指定)
			        %>
			        <%Call csDateKikanHtml(2)%>
		        </td>
	        </tr>
	        <tr>
<!-- 期間From -->
		        <td class="cell_field cell_select_field">
			        <%
			        '期間Fromセレクトボックス
					'	引数1  : 初期選択年(年度)
					'	引数2  : 初期選択年(月度)
					'	引数3  : 初期選択月(月度)
					'	引数4  : 初期選択年(日)
					'	引数5  : 初期選択月(日)
					'	引数6  : 初期選択日(日)
					'	引数7  : 選択可能最大年
					'	引数8  : 選択可能最最小
					'	引数9  : カレンダー表示位置(TOP)
					'	引数10 : カレンダー表示位置(LEFT)
					'	引数11 : カレンダー表示タイトル
			        %>
			        <%Call csDateFromHtml(apstrDefYear, Cint(left(apstrDefMonth,4)), Cint(right(apstrDefMonth,2)),Cint(left(apstrDefDay,4)), Cint(mid(apstrDefDay,6,2)), Cint(right(apstrDefDay,2)), Cint(left(apstrDefDay,4)), Cint(left(apstrDefDay,4))-URIAGE_YEARRANGE_PREV, 200, 100, "対象From")%>
		        </td>
				<%
				'期間Fromセレクト用hidden項目
				'	idTaCommon_MaxYear_Nendo_From   : 選択可能最大年(年度)
				'	idTaCommon_MinYear_Nendo_From   : 選択可能最小年(年度)
				'	idTaCommon_MaxYear_Gatsudo_From : 選択可能最大年(月度)
				'	idTaCommon_MinYear_Gatsudo_From : 選択可能最小年(月度)
				'	idTaCommon_MaxYear_Day_From     : 選択可能最大年(日)
				'	idTaCommon_MinYear_Day_From     : 選択可能最小年(日)
				%>
				<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<%= apstrDefYear %>">
				<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<%= apstrDefYear - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<%= left(apstrDefMonth,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<%= left(apstrDefMonth,4) - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Day_From"     value="<%= left(apstrDefDay,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Day_From"     value="<%= left(apstrDefDay,4) - URIAGE_YEARRANGE_PREV %>">
	        </tr>
	        <tr>
<!-- 期間To -->
		        <td class="cell_field cell_select_field">
			        <%
			        '期間Toセレクトボックス
					'	引数1  : 初期選択年(年度)
					'	引数2  : 初期選択年(月度)
					'	引数3  : 初期選択月(月度)
					'	引数4  : 初期選択年(日)
					'	引数5  : 初期選択月(日)
					'	引数6  : 初期選択日(日)
					'	引数7  : 選択可能最大年
					'	引数8  : 選択可能最最小
					'	引数9  : カレンダー表示位置(TOP)
					'	引数10 : カレンダー表示位置(LEFT)
					'	引数11 : カレンダー表示タイトル
			        %>
			        <%Call csDateToHtml(apstrDefYear, Cint(left(apstrDefMonth,4)), Cint(right(apstrDefMonth,2)),Cint(left(apstrDefDay,4)), Cint(mid(apstrDefDay,6,2)), Cint(right(apstrDefDay,2)), Cint(left(apstrDefDay,4)), Cint(left(apstrDefDay,4))-URIAGE_YEARRANGE_PREV, 200, 100, "対象To")%>
		        </td>
				<%
				'期間Toセレクト用hidden項目
				'	idTaCommon_MaxYear_Nendo_To   : 選択可能最大年(年度)
				'	idTaCommon_MinYear_Nendo_To   : 選択可能最小年(年度)
				'	idTaCommon_MaxYear_Gatsudo_To : 選択可能最大年(月度)
				'	idTaCommon_MinYear_Gatsudo_To : 選択可能最小年(月度)
				'	idTaCommon_MaxYear_Day_To     : 選択可能最大年(日)
				'	idTaCommon_MinYear_Day_To     : 選択可能最小年(日)
				%>
				<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"   value="<%= apstrDefYear %>">
				<input type="hidden" id="idTaCommon_MinYear_Nendo_To"   value="<%= apstrDefYear - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To" value="<%= left(apstrDefMonth,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To" value="<%= left(apstrDefMonth,4) - URIAGE_YEARRANGE_PREV %>">
				<input type="hidden" id="idTaCommon_MaxYear_Day_To"     value="<%= left(apstrDefDay,4) %>">
				<input type="hidden" id="idTaCommon_MinYear_Day_To"     value="<%= left(apstrDefDay,4) - URIAGE_YEARRANGE_PREV %>">
			<tr id="trShuturyoku">
				<td class="common_search_cell_header">出力内容</td>
				<td class="cell_field">
					<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0">
						<label for="rdoShuturyoku_0">店舗明細</label>
					<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1">
						<label for="rdoShuturyoku_1">総合計</label>
					<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" checked>
						<label for="rdoShuturyoku_2">店舗明細＋総合計</label>
				</td>

		<% select case Cstr(apintTenpoKbn)
		   case CON_TENPO %>
	        </tr>
	        <tr>
		<% end select %>
		        <td class="common_search_cell_header">
			        グラフ出力
		        </td>
        		<td class="sub_cell_field">
        			<input type="radio" name="rdoGraph" id="rdoGraph_1" value="<%= P_CON_PHASE_GRAPH%>" checked>
        			<label for="rdoGraph_1">実数グラフ</label>
        			<input type="radio" name="rdoGraph" id="rdoGraph_2" value="<%= P_CON_PHASE_GRAPH_KOUSEIHI%>">
        			<label for="rdoGraph_2">構成比グラフ</label>
        		</td>
	        </tr>
<%
' Add -S- Rev 13.2.27
		' 虎Corpの場合
		If apintToraCorpFlg = P_CON_TORA_CORP_ON Then
%>
	        <tr>
		        <td class="common_search_cell_header">
			        出力種類
		        </td>
        		<td class="sub_cell_field" colspan="3">
        			<input type="radio" name="rdoOutputType" id="rdoOutputType_0" value="0" checked>
        			<label for="rdoOutputType_0">時間別売上一覧</label>
        			<input type="radio" name="rdoOutputType" id="rdoOutputType_1" value="1">
        			<label for="rdoOutputType_1">IN/OUT別時間別売上一覧</label>
        		</td>
	        </tr>
<%
		End If
' Add -E- Rev 13.2.27
%>
	    </table>

		</td></tr>
		<tr><td>

			<%'【！必須！】フォームのリセット後に共通関数"cfInitDateSelect"を呼び出してください%>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_button img_right" id="imgReset">

		</td></tr>
		</table>

	    <%
	    '【！必須！】共通セレクトボックスを利用する場合、以下のhiddenを必ず作成して下さい
	    '　　　　　　　※セレクトボックスと同じFORM内に設置するようにして下さい
	    %>
	    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode%>">
	    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd%>">
	    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= CON_TENPO_KBN_TENPO%>">
	    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay%>">
		<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">

		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
<%' Add -S- Rev 13.2.27 %>
	<input type="hidden" name="hidToraCorpFlg" value="<%=apintToraCorpFlg%>">
	<input type="hidden" name="hidProcId" value="<%=Session("PROCID")%>">
<%' Add -E- Rev 13.2.27 %>
<%
		'画面遷移用hidden項目
		Call csMoveDisp_hiddenHtml(apstrDispCount,apstrCookieCount,"",apstrBackURL,apstrSeniMotoURL,apintKensakuFlg) 

		'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()
%>
    </form>
</div>
</div>

<%
'【！必須！】店舗検索レイヤーを利用する場合 ⇒ 以下プロシージャを必ず呼び出して下さい
Call csCreateTenpoSearchHtml()

End Sub

'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  機能概要　: 企業マスタの設定値を取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'************************************************************************
Function afGetHiduke()
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
    Dim xTemp
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	select case Cstr(apintTenpoKbn)
	case CON_ASPIT,CON_SV
		xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	case else
		xSql = xSql & "     , ISNULL(M_企業修正.店舗売上初期日付, 0)"
	end select
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngLogonKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, True)
		Case SQL_NG
			'ｴﾗｰ
			Call asOutputLogTxt("afGetHiduke","kensaku.asp",xSql,"")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintError = 1
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xarrTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xarrTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CInt(xarrTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xarrTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xarrTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(apstrSysDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrKitenDay, xTemp)
	
	'初期表示年月日を算出
	apstrDefDay = Format(DateAdd("d", (-1 * xintDefDay), apstrSysDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(apstrDefDay, xstrKessanD, xintGetudoFlg, apstrDefMonth)
	'初期表示年度を算出
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'正常終了
	afGetHiduke = True
End Function

'************************************************************************
'*  関数名		: asMakeTenpoSelector
'*  機能概要	: 店舗セレクトボックスを生成
'*  引数		: vRowSpan：テーブル行数
'*  備考　		:
'*  更新履歴	: Rev 11.7.7 新規作成 by 田坂
'************************************************************************
Sub asMakeTenpoSelector(Byval vRowSpan,Byval vSize)
	select case Cstr(apintTenpoKbn)
	case CON_HONBU,CON_SV
%>
				<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" rowspan="<%= vRowSpan%>" width="90px">
					店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td class="cell_field cell_select_field" width="300px" rowspan="<%= vRowSpan%>">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%= vSize%>" multiple style="display:none;">
					</select>
				</td>
<%
	end select
End Sub

Sub asSetSearchItem()
'************************************************************************
'*  関数名      : Sub asSetSearchItem() 
'*  機能概要    : 検索条件設定(画面遷移時)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 11.7.26 新規作成  by 田坂
'*  　　　  　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'************************************************************************
Dim xArr
Dim xBackFlg
Dim xBackURL

	'遷移回数取得
	Call cfMoveCount(apstrCookieCount, apstrDispCount)
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
	
	'戻り先URL初期化
	xBackURL = ""

	'遷移回数が1回以上(遷移している場合)は、検索用Cookieから設定値を取得する
	If request("hidDispCount") <> "" Then
		'cookieより値取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apstrDispCount,xArr)
		
		xBackURL = xArr("hidSeniMot")		  '遷移元URL設定

		'検索実行ﾌﾗｸﾞ
		apintKensakuFlg = xArr("nextSearchExecuteFlg")
%>
		<script type="text/javascript">
		$(function(){
			// 年度・月度・日
			$("#rdoDateJyoken_" + "<%=xArr("rdoDateJyoken")%>").attr('checked', 'checked');
			$("#rdoDateJyoken_" + "<%=xArr("rdoDateJyoken")%>").click();

			// 単日指定・範囲指定
			$("#rdoDateKikan_" + "<%=xArr("rdoDateKikan")%>").attr('checked', 'checked');
			$("#rdoDateKikan_" + "<%=xArr("rdoDateKikan")%>").click();
			
			//表示期間From
			$("#idFromYear").val(<%=xArr("selFromYear")%>);
			$("#idFromMonth").val("<%=xArr("selFromMonth")%>");
			$("#idFromDay").val("<%=xArr("selFromDay")%>");

			//表示期間To
			$("#idToYear").val(<%=xArr("selToYear")%>);
			$("#idToMonth").val("<%=xArr("selToMonth")%>");
			$("#idToDay").val("<%=xArr("selToDay")%>");

			// 来店時間・精算時間
			$("#rdoJikan_" + "<%=xArr("rdoJikan")%>").attr('checked', 'checked');
			$("#rdoJikan_" + "<%=xArr("rdoJikan")%>").click();

			// 客数順・金額順・時間順
			$("#rdoSortOrder_" + "<%=xArr("rdoSortOrder")%>").attr('checked', 'checked');
			$("#rdoSortOrder_" + "<%=xArr("rdoSortOrder")%>").click();

			// 出力内容
			$("#rdoShuturyoku_" + "<%=xArr("rdoShuturyoku")%>").attr('checked', 'checked');
			$("#rdoShuturyoku_" + "<%=xArr("rdoShuturyoku")%>").click();

// Add -S- Rev 13.2.27
			// 出力種類
			$("#rdoOutputType_" + "<%=xArr("rdoOutputType")%>").attr('checked', 'checked');
			$("#rdoOutputType_" + "<%=xArr("rdoOutputType")%>").click();
// Add -E- Rev 13.2.27
		})
		</script>
		<!-- 企業セレクトボックス -->
		<input type="hidden" id="idSelect_Kigyo_InitValue"    name="Select_Kigyo_InitValue"    value="<%=xArr("KigyoCd")%>">
		<!-- 店舗セレクトボックス -->
		<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="<%=xArr("TenpoCd")%>">
		<!-- 明細部店舗セレクトボックス -->
		<%If xArr("MeisaiselKigyo") <> "" Then %>
			<input type="hidden" id="hidselTenpo_meisai" value="<%=right("0000000" & xArr("MeisaiselKigyo"),8)%><%=right("0000" & xArr("MeisaiselTenpo"),5)%>">
		<%End If %>

		<input type="hidden" id="reset_rdoDateJyoken" value="<%=xArr("rdoDateJyoken")%>">
		<input type="hidden" id="reset_rdoDateKikan" value="<%=xArr("rdoDateKikan")%>">
		<input type="hidden" id="reset_idFromYear" value=<%=xArr("selFromYear")%>>
		<input type="hidden" id="reset_idFromMonth" value="<%=xArr("selFromMonth")%>">
		<input type="hidden" id="reset_idFromDay" value="<%=xArr("selFromDay")%>">
		<input type="hidden" id="reset_idToYear" value=<%=xArr("selToYear")%>>
		<input type="hidden" id="reset_idToMonth" value="<%=xArr("selToMonth")%>">
		<input type="hidden" id="reset_idToDay" value="<%=xArr("selToDay")%>">
		<input type="hidden" id="reset_rdoShuturyoku" value="<%=xArr("rdoShuturyoku")%>">
		<input type="hidden" id="reset_rdoJikan" value="<%=xArr("rdoJikan")%>">
		<input type="hidden" id="reset_rdoSortOrder" value="<%=xArr("rdoSortOrder")%>">
<%
	End If
	
	'戻り遷移先URL設定
	Call csSetBackURL("",xBackFlg,xBackURL,apstrBackURL,apstrSeniMotoURL)
	
End Sub

' Add -S- Rev 13.2.27
'************************************************************************
'*	関数名	  : asErrorHTML 
'*	機能概要  : エラー時のHTML文作成
'*	引数	  : 無し
'*	備考	  :
'*  更新履歴: Rev.13.2.27 新規作成 by 福岡
'************************************************************************
Sub asErrorHTML()
	Dim xMsg
	Dim xIdx

	'エラー分別
	Select Case apintErrCd
	Case 1
		'「企業マスタより決算月・決算日を取得できませんでした」
		xMsg = MSG_INF009
	Case 2
		'「店舗マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006, "{0}", "店舗マスタ")
	Case 3
		'「企業マスタに必要なデータが存在しませんでした」
		xMsg = Replace(MSG_INF006, "{0}", "企業マスタ")
	End Select

%>
<br>
<body>
<form name="frmKensaku" id="idFrmKensaku">
<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><b><%= xMsg%></b></font>
	</td>
</tr>
</table>
<input type="hidden" id="selTenpo_meisai" value="0">
<input type="hidden" name="nextSearchExecuteFlg" value="0">
</form>
<script language="javascript">
<!--

	$("#imgSearch").hide();
	$("#imgPreview").hide();
	$("#imgPdfBase").hide();
	$("#idSearchLayer").hide();
	$("#imgGraph").hide();
		
	//検索部非表示
	if ($("#divKensaku").length!=0){
		$("#divKensaku").hide();
	}

//-->
</script>
</body>
</html>
<%
End Sub
' Add -E- Rev 13.2.27
%>
