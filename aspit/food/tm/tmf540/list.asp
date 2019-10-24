<!-- list.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業態マスタの検索結果領域を作成する
'*  備考　　　　　:
'*  更新履歴　　  : 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
'検索画面用変数
Dim agstrTblData()		'検索結果データ
Dim aglngRcdNum			'レコードナンバー
Dim aglngTotalData		'検索データ総数
Dim agstrResultFlg      '検索結果フラグ
Dim aglngCnt			'カウンタ
Dim agstrKihonExi       '企業基本設定有無

' ---- 検索条件 ----
Dim agintHyoujiKensu	'表示件数
Dim agintKihonSettei    '基本設定有無
Dim agintKensakuHoukou  '前へ or 次へ

Dim agintDataGet        '業態ﾃｰﾌﾞﾙからデータが取得できたか否か

'検索画面用定数
Const INIT_DISP_CNT = 5     '初期表示件数
Const SEARCH_EXIST_DATA = 1 '基本設定="設定有"
Const SEARCH_NO_DATA = 2    '基本設定="未設定"
Const SEARCH_ALL = 3        '基本設定="全て"

	'結果HTML出力前処理(**これがないとAjaxでロード時、文字化けします)
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'業態検索画面メイン処理呼び出し
	Call asSearchMain()
%>

<%
Sub asSearchMain()
'************************************************************************
'*  関数名　　: Sub asSearchMain() 
'*  版数　　　: 001
'*  機能概要　: 条件による業態の検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
	'検索条件取得
	'初期値(画面の初期ロード時)
	agintHyoujiKensu = INIT_DISP_CNT
	agintKihonSettei = SEARCH_ALL
	agintKensakuHoukou = 0
	aglngRcdNum = 0
	
	'表示対象件数
	if CStr(Request("DispMaxCnt")) <> "" then
		agintHyoujiKensu = CLng(Trim(CStr(Request("DispMaxCnt"))))
	end if
	
	'基本設定有無
	if CStr(Request("ConfigStatus")) <> "" then
		agintKihonSettei = CInt(Trim(CStr(Request("ConfigStatus"))))
	end if
	
	'検索方向
	if CStr(Request("Houkou")) <> "" then
		agintKensakuHoukou = CInt(Trim(CStr(Request("Houkou"))))
	end if
	
	'レコード番号
	if CStr(Request("RcdNumber")) <> "" then
		aglngRcdNum = CInt(Trim(CStr(Request("RcdNumber"))))
	end if
	
	
	'企業基本設定の有無をチェック
	xStr = "SELECT CASE WHEN 企業CD IS NOT NULL THEN '有' ELSE '' END AS 企業基本設定 "
	xStr = xStr & " FROM M_売上基本"
	xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCD") 
	select case cfGetSearchData(xStr,agstrKihonExi,true)
	case SQL_NG
		'エラー時の処理
		Call csOutputLogTxt(Err.Number, "asSearchMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
		Call asSearchErrorHTML(SQL_NG)
		exit sub
	end select
	
	'SQL文(業態リスト取得)
	xStr = "SELECT M_業態.業態CD,業態名称,Case WHEN M_売上業態基本.企業CD is null THEN '　' ELSE '有' END"
	xStr = xStr & ",M_売上基本.企業CD"
	xStr = xStr & " from M_業態"
	xStr = xStr & " LEFT JOIN M_売上業態基本"
	xStr = xStr & " ON M_業態.企業CD=M_売上業態基本.企業CD"
	xStr = xStr & " AND M_業態.業態CD=M_売上業態基本.業態CD"
	xStr = xStr & " LEFT JOIN M_売上基本"
	xStr = xStr & " ON M_業態.企業CD=M_売上基本.企業CD"
	xStr = xStr & " where M_業態.企業CD = " & Session("WK_ComCD") 
	
	'検索条件による条件追加
	select case agintKihonSettei
	case SEARCH_EXIST_DATA
		'基本設定 = 設定有
		xStr = xStr & " AND "
		xStr = xStr & " M_売上業態基本.企業CD IS NOT NULL " 
	case SEARCH_NO_DATA
		'基本設定 = 設定なし
		xStr = xStr & " AND "
		xStr = xStr & " M_売上業態基本.企業CD IS NULL " 
	end select
	
	xStr = xStr & " order by M_業態.業態CD"
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,agintHyoujiKensu,aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		redim preserve agstrTblData(3,0)
		aglngRcdNum = 0
		aglngTotalData = 1
		agintDataGet = SQL_DATA_NONE
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMF540")
		Call asSearchErrorHTML(SQL_NG)
		exit sub
	end select
	
	'結果HTML出力
	Call asSearchResultHTML()
	
end sub
%>

<%
Sub asSearchResultHTML()
'************************************************************************
'*  関数名　　: Sub asSearchResultHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
Dim xHrefS
Dim xHrefE
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim xTotalPage		'総ﾍﾟｰｼﾞ数
Dim xKensu          '総件数(検索結果表示用)
Dim xNowPage		'現在のﾍﾟｰｼﾞ
Dim xIdx			'カウンタ

	'ページ判定処理
	'初期設定(次へ・前へ非表示)
	apblnNextBtn="hidden"
	apblnBackBtn="hidden"
	
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="hidden"
		apblnBackBtn="visible"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn="visible"
		apblnBackBtn="visible"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn="visible"
		apblnBackBtn="hidden"
	end select
	
	xTotalPage = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) '総ページ数
	xNowPage   = aglngRcdNum/CInt(agintHyoujiKensu)+1 '現在のページ番号
	
	'表示対象が「企業基本」のみでない場合は、取得データの件数に1をプラス
	'(企業基本の分をデータ件数に入れる)
	if agintDataGet = SQL_DATA_NONE then
		xKensu = aglngTotalData
	else
		xKensu = aglngTotalData + 1
	end if
%>

<div id="divSearchResult">
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="common_search_cell_header" valign="middle">
			<table width="100%">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="140px" class="common_search_cell_title">
					検　索　結　果
					<input type="hidden" id="hidSearch_DispMaxCnt" value="<% = aglngTotalData %>" />
					<input type="hidden" id="hidSearch_RcdNumber" value="<% = aglngRcdNum %>" />
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnPrevData" alt="前のデータ" class="img_button"
					 onclick="asjMovePrevPage();" style="visibility:<%=apblnBackBtn%>;" />
				</td>
				<td class="common_search_cell_title">
					件数：<strong><% = xKensu %></strong>件（
					<select size="1" id="selSearchGyotaiPage" onchange="asjMovePage(this.value)" style="width: 45px">
						<%	For xIdx = 1 To xTotalPage %>
						<option value="<% = xIdx %>" <% If xIdx = xNowPage Then Response.Write "selected" %>><% = xIdx %></option>
						<%	Next %>
					</select>
					 / <% = xTotalPage %>）
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnNextData" alt="次のデータ" class="img_button"
					 onclick="asjMoveNextPage();" style="visibility:<%=apblnNextBtn%>;" />
				</td>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
	<!-- 検索結果部 -->
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="44px" />
		<col />
		<col width="60px" />
	</colgroup>
	<tr>
		<td class="common_search_cell_header cell_center">業態CD</td>
		<td class="common_search_cell_header cell_center">業 態 名 称</td>
		<td class="common_search_cell_header cell_center">設定</td>
	</tr>
	</table>
	
    <div style="width: 597px; height:230px; overflow:auto; padding:0; margin-left:12px; text-align:left;">
      <table width="580px" class="tbl_radius tbl_shadow tbl_border" style="margin:0">
      <colgroup>
		<col width="44px" />
		<col />
		<col width="60px" />
	  </colgroup>
      <tr>
		<td class="common_search_cell_header sub_cell_header3 cell_left" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;
		  <a href="javascript:frmMeisai.hidGyotaiCd.value='';frmMeisai.hidGyotaiNm.value='';frmMeisai.hidPhase.value='0';
		           frmMeisai.submit();afSetUpdEna(1);">
		  <% = "企業基本設定" %></a>
		</td>
		<td class="common_search_cell_header sub_cell_header3 cell_center"><%=agstrKihonExi%></td>
      </tr>
<%
	'企業基本設定以外のデータが取得できている場合のみ、ループ
	if agintDataGet <> SQL_DATA_NONE then
		aglngCnt = 0
		Do until aglngCnt > ubound(agstrTblData,2) %>
			<tr>
<%			if isNull(agstrTblData(3,aglngCnt)) then
				xHrefS=""
				xHrefE=""
			else
				xHrefS="<a href=""javascript:frmMeisai.hidGyotaiCd.value='" & agstrTblData(0,aglngCnt) & "';frmMeisai.hidGyotaiNm.value='" & agstrTblData(1,aglngCnt) & "';frmMeisai.hidPhase.value='0';frmMeisai.submit();afSetUpdEna(1);"">"
				xHrefE="</a>"
			end if
%>
			<!-- 業態CD -->
			<td class="sub_cell_field cell_right">
			  <%=xHrefS%><% = agstrTblData(0,aglngCnt) %><%=xHrefE%></td>
			<!-- 業態名称 -->
			<td class="sub_cell_field cell_left">
			  <%=xHrefS%><% = agstrTblData(1,aglngCnt) %><%=xHrefE%></td>
			<!-- 設定 -->
			<td class="sub_cell_field cell_center">
			  <% = agstrTblData(2,aglngCnt) %></td></tr>	
<%			
			'カウンタアップ
			aglngCnt = aglngCnt + 1
		Loop 
	end if %>
	</table>
  </div>
  <table width="580px" class="common_search_tbl_margin">
	  <tr>
	    <td>
	      <span style="color: red;">
	        <span style="font-weight: bold;">注1)</span>
	        業態単位の設定を行うには企業の基本設定を先に設定する必要があります
		    <br />
		    <span style="font-weight: bold;">注2)</span>
		    基本設定と同じ設定の業態は別途設定をする必要はありません
		  </span>
		</td>
	  </tr>
  </table>
</div>
<%
end sub
%>

<%
Sub asSearchErrorHTML(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asSearchErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成(エラー時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'************************************************************************
Dim apstrMsg '表示ﾒｯｾｰｼﾞ

  select case apintMsgCd
	case SQL_DATA_NONE
		apstrMsg = Replace(MSG_INF005,"{0}","業態")
	case SQL_NG
		apstrMsg = MSG_ERR001
	end select
%>

  <div id="divSearchResult">
	<table width="580px" class="tbl_cener">
	  <tr>
	    <td width="90%" height="50px" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = apstrMsg %></span>
		</td>
	  </tr>
	</table>
  </div>
<%
end sub
%>