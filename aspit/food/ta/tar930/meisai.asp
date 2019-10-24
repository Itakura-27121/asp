<!-- list.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索結果領域を作成する
'*  備考　　　　　:
'*  更新履歴　	  : Rev12.5.01 新規作成 by 佐藤
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
Dim aplngKigyoCd			'ﾛｸﾞｵﾝ企業CD
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apintFcKbn              'FC区分


'検索画面用変数
Dim agstrTblData()		'検索結果データ
Dim aglngRcdNum			'レコードナンバー
Dim aglngTotalData		'検索データ総数
Dim agstrResultFlg      '検索結果フラグ
Dim aglngCnt			'カウンタ

Dim xstrSelectedVal		'画面情報 - 選択店舗の表示順番号


' ---- 検索条件 ----
Dim agintHyoujiKensu	'表示件数
Dim agintselKigyoCd		'選択企業CD

Dim agstrCDateF			'キャンペーン期間FROM
Dim agstrCDateT			'キャンペーン期間TO

Dim agintCCodeF			'キャンペーンCDFROM
Dim agintCCodeT			'キャンペーンCDTO

Dim agstrCName			'キャンペーン名

Dim agintTenpoCd		'選択店舗

Dim agintKensakuHoukou  '前へ or 次へ


Const P_CON_PHASE_SELECT_TENPO = 1		'キャンペーン登録店舗セレクト
Const P_CON_PHASE_SEARCH_CAMPAIN = 2	'キャンペーン名選択
Const P_CON_PHASE_SEARCH_TENPO = 3		'キャンペーン登録店舗選択

Const P_CON_NEXT = 1		'次へ
Const P_CON_PREV = 2		'前へ


'検索画面用定数
Const INIT_DISP_CNT = 5     '初期表示件数


	Call asMain
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
	

	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	

	'結果HTML出力前処理(**これがないとAjaxでロード時、文字化けします)
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	apintFcKbn		= Cint(Right(Trim(CStr(SESSION("PROCID"))), 1))
	aplngKigyoCd	= CLng(Session("wk_ComCD"))					'ﾛｸﾞｵﾝ企業CD
	apstrSvrUserId	= Session("LogonId")						'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	
	apintMode		= Cint(Request("ProcessMode"))				'処理モード
	
	
	Select Case apintMode
	Case P_CON_PHASE_SELECT_TENPO
		'（メイン画面）キャンペーン登録店舗名セレクト用データ取得
		Call asLoadTenpoSelect()
		
	Case P_CON_PHASE_SEARCH_CAMPAIN
		'（検索画面・キャンペーン名選択）検索実行処理
		Call asSearchMain_Campaign()
		
	Case P_CON_PHASE_SEARCH_TENPO
		'（検索画面・キャンペーン登録店舗選択）検索実行処理
		Call asSearchMain_Tenpo()
	end select
		
	
end sub
%>

<%
Sub asLoadTenpoSelect()
'************************************************************************
'*	関数名	  : asLoadTenpoSelect
'*	機能概要  : キャンペーン登録店舗選択肢を生成
'*	引数	  : 無し
'*	備考	  :
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
	Dim aplngCampaignCd

    dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	Dim xIdx
	Dim xSelKigyoCd
	
	
	aplngCampaignCd = CLng(Request("hidCampaignCd"))
	xSelKigyoCd = CStr(Trim(Request("hidReqKigyoCd")))

	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
    xSql = ""
    xSql = xSql & " SELECT MT.表示企業CD,MT.表示店舗CD,MT.表示名称,MT.表示順 "
    
    xSql = xSql & " FROM " & cfGetTargetMasterTableName(apintFcKbn) & " MT "
    
    xSql = xSql & " INNER JOIN M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
    xSql = xSql & " ON  MT.表示企業CD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD "
    xSql = xSql & " AND MT.表示店舗CD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD "
    
    xSql = xSql & " WHERE MT.ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
    
    if (apintFcKbn = 3) then
		xSql = xSql & " AND MT.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "' "
    end if
    
    xSql = xSql & " AND MT.表示店舗区分 = 0 "
    xSql = xSql & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd
    xSql = xSql & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = " & xSelKigyoCd
        
    xSql = xSql & " GROUP BY MT.表示企業CD,MT.表示店舗CD,MT.表示名称,MT.表示順 "
    xSql = xSql & " ORDER BY MT.表示順 "
	

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TAR930")
		Response.End()
	
	Case SQL_DATA_NONE
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TAR930")
       Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False

	'選択無し行を作成
	xintOptionIdx = xintOptionIdx + 1
	Redim xarrOptionTbl(3, xintOptionIdx)
	xarrOptionTbl(0, xintOptionIdx) = "0"
	xarrOptionTbl(1, xintOptionIdx) = "選択無し"
	xarrOptionTbl(2, xintOptionIdx) = "0"
	xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectoeOption_0"

	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(3, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = xTempTbl(3, xIdx)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
			xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectoeOption_" & xTempTbl(3, xIdx)
		Next
	End If
	
	'最初の行を初期選択
	xarrOptionTbl(2, 0) = "1"
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintOptionIdx <> -1 Then
		For xIdx = 0 To UBound(xarrOptionTbl, 2)
%>
<option id="<%= xarrOptionTbl(3, xIdx)%>" value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
		Next
	End If
	
%>
<%
End Sub
%>

<%
Sub asSearchMain_Tenpo()
'************************************************************************
'*  関数名　　: Sub asSearchMain_Tenpo() 
'*  版数　　　: 001
'*  機能概要　: 条件によるキャンペーン登録店舗の検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
Dim xStr

Dim xstrCodeFrom		'検索条件 - 店舗CD From
Dim xstrCodeTo			'検索条件 - 店舗CD To
Dim xstrCName			'検索条件 - 店舗Name
Dim xSelKigyoCd			'検索条件 - 選択企業CD(キャンペーン実施の企業)


	'検索条件取得
	'初期値(画面の初期ロード時)
	agintHyoujiKensu = INIT_DISP_CNT
	agintKensakuHoukou = 0
	aglngRcdNum = 0
	
	Set objBASP = Server.CreateObject("BASP21")
	
	xstrSelectedVal   = "," & Trim(CStr(Request("SelectedVal"))) & ","
	xstrCodeFrom      = Trim(CStr(Request("CodeFrom")))
	xstrCodeTo        = Trim(CStr(Request("CodeTo")))
	xstrCName		= objBASP.Base64(Trim(CStr(Request("CName"))), 5)
	xSelKigyoCd = Trim(CStr(Request("hidReqKigyoCd")))
	
	'表示対象件数
	agintHyoujiKensu = CInt(Trim(CStr(Request("DispMaxCnt"))))
	
	'検索方向
	agintKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	
	'レコード番号 
	aglngRcdNum = CInt(Trim(CStr(Request("StartNum"))))
	
	agintCCodeF = Clng(Trim(CStr(Request("hidCampaignCd"))))
	
    xStr = ""
    xStr = xStr & " SELECT MT.表示企業CD,MT.表示店舗CD,MT.表示名称,MT.表示順 "
    
    xStr = xStr & " FROM " & cfGetTargetMasterTableName(apintFcKbn) & " MT "
    
    xStr = xStr & " INNER JOIN M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
    xStr = xStr & " ON  MT.表示企業CD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD "
    xStr = xStr & " AND MT.表示店舗CD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD "
    
    xStr = xStr & " WHERE MT.ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd

    if (apintFcKbn = 3) then
		xStr = xStr & " AND MT.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "' "
   end if
    
 	'コード(FROM)
    If xstrCodeFrom <> "" Then
		xStr = xStr & " AND MT.表示店舗CD >= " & xstrCodeFrom 
    end if
    
 	'コード(FROM)
    If xstrCodeTo <> "" Then
		xStr = xStr & " AND MT.表示店舗CD <= " & xstrCodeTo 
    end if
    
    '名称
	If xstrCName <> "" Then
	    xStr = xStr & " AND MT.表示名称 LIKE '%" & xstrCName & "%'"
	End If
	    
    xStr = xStr & " AND MT.表示店舗区分 = 0 "
    xStr = xStr & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD = " & agintCCodeF
    xStr = xStr & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = " & xSelKigyoCd
    
    xStr = xStr & " GROUP BY MT.表示企業CD,MT.表示店舗CD,MT.表示名称,MT.表示順 "
    xStr = xStr & " ORDER BY MT.表示順 "
        

    '検索データの取得
    agstrResultFlg = cfMkSearchTbl(xStr, agintKensakuHoukou, agintHyoujiKensu, aglngRcdNum, aglngTotalData, agstrTblData, True)
    Select Case agstrResultFlg
    Case SQL_DATA_NONE,SQL_NG
    'データ無し処理
        Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TAR930")
        Call asSearchErrorHTML(agstrResultFlg, "divTenpoSearchResult")
        Exit Sub
    End Select

	'結果HTML出力
	Call asSearchResultHTML_Tenpo()
	
end sub
%>
<%
Sub asSearchResultHTML_Tenpo()
'************************************************************************
'*  関数名　　: Sub asSearchResultHTML_Tenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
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
	
%>

	<div id="divTenpoSearchResult">

	<%'次へ、前へボタン%>
	<table align="center" width="100%" style="margin-top:10px;">
	<tr>
		<td align="center" width="50%">
			<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnPrevData" alt="前のデータ" class="img_button"
			 onclick="afExecuteTenpoSearch(<% = P_CON_PREV %>,<% = aglngRcdNum %>);" style="visibility:<%=apblnBackBtn%>;" />
		</td>
		<td align="center" width="50%">

			<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnNextData" alt="次のデータ" class="img_button"
			 onclick="afExecuteTenpoSearch(<% = P_CON_NEXT %>,<% = aglngRcdNum %>);" style="visibility:<%=apblnNextBtn%>;" />
		</td>
	<tr>
	</table>

	<%'全選択、選択解除ボタン%>
	<table width="100%" style="margin-top:10px;">
	<tr>
		<td align="left">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button" onclick="afTenpoMultiSelectCheckBox_AllCheck();">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button" onclick="afTenpoMultiSelectCheckBox_AllCheckOff();">
		</td>
	<tr>
	</table>

	<%'明細部%>
	<table id="idTenpoSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
	<tr>
		<td class="common_search_cell_header" style="text-align:center;" colspan="3">
			件数：<strong><%= aglngTotalData%></strong>件（
			<select size="1" onchange="asjMovePage(<% = P_CON_PHASE_SEARCH_TENPO %>,this.value);" id=select1 name=select1>
				<%For xIdx = 1 To xTotalPage%>
				<option value="<%= xIdx%>" <%If xIdx = xNowPage Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next %>
			</select>
			 / <%= xTotalPage%>ページ）
		</td>
	</tr>
	<tr>
		<td class="common_search_cell_header" width="5%"></td>
		<td class="common_search_cell_header" width="15%">コード</td>
		<td class="common_search_cell_header" width="*">名称</td>
	</tr>
	<%For xIdx = 0 To UBound(agstrTblData, 2)%>
	<tr>
		<td class="common_search_cell_field">
			<%If InStr(xstrSelectedVal, "," & agstrTblData(3, xIdx) & ",") <> 0 Then%>
			<input type="checkbox" value="<%= agstrTblData(3, xIdx)%>" onclick="afOnChangeTenpoMultiSelectCheckBox(this);" checked id=checkbox1 name=checkbox1>
			<%Else%>
			<input type="checkbox" value="<%= agstrTblData(3, xIdx)%>" onclick="afOnChangeTenpoMultiSelectCheckBox(this);" id=checkbox2 name=checkbox2>
			<%End If%>
		</td>
		<td class="common_search_cell_field" style="text-align:right;">
			<%= agstrTblData(1, xIdx)%>
		</td>
		<td class="common_search_cell_field">
			<%= agstrTblData(2, xIdx)%>
		</td>
	</tr>
	<%Next%>
	</table>
	</div>

<%
end sub
%>
<%
Sub asSearchMain_Campaign()
'************************************************************************
'*  関数名　　: Sub asSearchMain_Campaign() 
'*  版数　　　: 001
'*  機能概要　: 条件によるキャンペーン名の検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
Dim xStr


	'検索条件取得
	'初期値(画面の初期ロード時)
	agintHyoujiKensu = INIT_DISP_CNT
	agintKensakuHoukou = 0
	aglngRcdNum = 0
	
	Set objBASP = Server.CreateObject("BASP21")
	
	
	'表示対象件数
	agintHyoujiKensu = CInt(Trim(CStr(Request("DispMaxCnt"))))
	
	'選択企業CD
	agintselKigyoCd = CLng(Trim(CStr(Request("selKigyoCd"))))
	
	'キャンペーン期間(FROM)
	agstrCDateF = Request("CYearF") & "/" &  Request("CMonthF") & "/" & Request("CDAYF")
	
	'キャンペーン期間(TO)
	if (Request("CYearT") = "") then
		agstrCDateT = "9999/99/99"
	else
		agstrCDateT = Request("CYearT") & "/" &  Request("CMonthT") & "/" & Request("CDAYT")
	end if
	
	
	'キャンペーンCD(FROM)
	agintCCodeF = Trim(CStr(Request("CCodeF")))
	
	'キャンペーンCD(TO)
	agintCCodeT = Trim(CStr(Request("CCodeT")))
	
	'キャンペーン名
	agstrCName = objBASP.Base64(Trim(CStr(Request("CName"))), 5)

	'選択店舗
	agintTenpoCd = Trim(CStr(Request("selTenpoCd")))
	
	'検索方向
	agintKensakuHoukou = CInt(Trim(CStr(Request("Houkou"))))
	
	'レコード番号
	aglngRcdNum = CInt(Trim(CStr(Request("RcdNumber"))))
	

	'SQL
    xStr = "SELECT M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD,M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝ名 "
    xStr = xStr & " ,M_ｷｬﾝﾍﾟｰﾝ設定.開始日,M_ｷｬﾝﾍﾟｰﾝ設定.終了日,M_ｷｬﾝﾍﾟｰﾝ設定.企業CD,M_企業.企業略称 "

	'【M_ｷｬﾝﾍﾟｰﾝ設定】
    xStr = xStr & " FROM M_ｷｬﾝﾍﾟｰﾝ設定 "

	'【M_ｷｬﾝﾍﾟｰﾝ設定詳細】
    xStr = xStr & " INNER JOIN M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
    xStr = xStr & " ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD "
    xStr = xStr & " AND M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD "
    
    '【MT_店舗選択表示/MT_店舗選択表示_See/MT_店舗選択表示_Sor/MT_店舗選択表示_Svr】
    xStr = xStr & " INNER JOIN " & cfGetTargetMasterTableName(apintFcKbn) & " MT "
    xStr = xStr & " ON  M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = MT.表示企業CD "
    xStr = xStr & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = MT.表示店舗CD "
    xStr = xStr & " AND MT.ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd & " "
    if (agintTenpoCd <> "0") then
		xStr = xStr & " AND MT.表示順 = " & agintTenpoCd
    end if
    
    '【M_企業】
    xStr = xStr & " LEFT JOIN M_企業 ON "
    xStr = xStr & "  M_企業.企業CD = M_ｷｬﾝﾍﾟｰﾝ設定.企業CD "

    select case apintFcKbn
    case 0 '本部・店舗
 		xStr = xStr & " WHERE M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = " & aplngKigyoCd
	    
    case 1,2 'ｼﾞｰｻﾞｰ
 		xStr = xStr & " WHERE M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = " & agintselKigyoCd
    
    case 3 'SVR
		xStr = xStr & " WHERE MT.ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrSvrUserId & "' "
    end select
    
	xStr = xStr & " AND MT.表示店舗区分 = 0"

 	'対象期間
	xStr = xStr & " AND (M_ｷｬﾝﾍﾟｰﾝ設定.開始日 between '" & agstrCDateF & "' and '" & agstrCDateT & "' "
	xStr = xStr & " or   M_ｷｬﾝﾍﾟｰﾝ設定.終了日 between '" & agstrCDateF & "' and '" & agstrCDateT & "' "
	xStr = xStr & " or  (M_ｷｬﾝﾍﾟｰﾝ設定.開始日 >= '" & agstrCDateF & "' and M_ｷｬﾝﾍﾟｰﾝ設定.終了日 <='" & agstrCDateT & "')) "
    
 	'コード(FROM)
	If agintCCodeF <> "" Then
	    xStr = xStr & " AND M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD >= " & agintCCodeF 
	End If

	'コード(TO)
	If agintCCodeT <> "" Then
	    xStr = xStr & " AND M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD <= " & agintCCodeT 
	End If   

	'キャンペーン名
	If agstrCName <> "" Then
	    xStr = xStr & " AND M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝ名 LIKE '%" & agstrCName & "%'"
	End If
	
	'店舗CD
	If agintTenpoCd <> "0" Then
	    xStr = xStr & " AND MT.表示順 = " & agintTenpoCd 
	End If

	xStr = xStr & " group by M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD,M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝ名,M_ｷｬﾝﾍﾟｰﾝ設定.開始日,M_ｷｬﾝﾍﾟｰﾝ設定.終了日,M_ｷｬﾝﾍﾟｰﾝ設定.企業CD, M_企業.企業略称 "
	
	xStr = xStr & " order by M_ｷｬﾝﾍﾟｰﾝ設定.企業CD,M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD "


    '検索データの取得
    agstrResultFlg = cfMkSearchTbl(xStr, agintKensakuHoukou, agintHyoujiKensu, aglngRcdNum, aglngTotalData, agstrTblData, True)
    Select Case agstrResultFlg
    Case SQL_DATA_NONE,SQL_NG
    'データ無し処理
       Call csOutputLogTxt(Err.Number, "asSearchMain_Campaign(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "TAR930")
       Call asSearchErrorHTML(agstrResultFlg, "divCampaignSearchResult")
       Exit Sub
    End Select

	'結果HTML出力
	Call asSearchResultHTML_Campaign()
	
end sub
%>

<%
Sub asSearchResultHTML_Campaign()
'************************************************************************
'*  関数名　　: Sub asSearchResultHTML_Campaign() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************

Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim xTotalPage		'総ﾍﾟｰｼﾞ数
Dim xKensu          '総件数(検索結果表示用)
Dim xNowPage		'現在のﾍﾟｰｼﾞ
Dim xIdx			'カウンタ

Dim xTmpKigyoCd		'企業CD(ﾌﾞﾚｲｸ判定用)

	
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
	
%>

	<div id="divCampaignSearchResult">

	<table align="center" width="100%" style="margin-top:10px;">
	<tr>
		<td align="center" width="50%">
			<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnPrevData" alt="前のデータ" class="img_button"
			 onclick="asjSearch_Begin(<% = P_CON_PREV %>,<% = aglngRcdNum %>);" style="visibility:<%=apblnBackBtn%>;" />
		</td>
		<td align="center" width="50%">
			<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnNextData" alt="次のデータ" class="img_button"
			 onclick="asjSearch_Begin(<% = P_CON_NEXT %>,<% = aglngRcdNum %>);" style="visibility:<%=apblnNextBtn%>;" />
		</td>
	<tr>
	</table>

	
	<!-- 検索結果部 -->
	<table id="idCampaignSearchArea_MeisaiTable" style="width:100%; margin-bottom:10px;">
	<tr>
		<td class="common_search_cell_header" style="text-align:center;" colspan="3">
			件数：<strong><%= aglngTotalData%></strong>件（
			<select size="1" onchange="asjMovePage(<% = P_CON_PHASE_SEARCH_CAMPAIN %>,this.value)" id=select1 name=select1>
				<%For xIdx = 1 To xTotalPage%>
				<option value="<%= xIdx%>" <%If xIdx = xNowPage Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>
			 / <%= xTotalPage%>ページ）
		</td>
	</tr>	
	
	<tr>
		<td class="common_search_cell_header cell_center" width="15%">コード</td>
		<td class="common_search_cell_header cell_center" width="*">名称</td>
	</tr>

<%
		aglngCnt = 0
		xTmpKigyoCd = ""
		
		Do until aglngCnt > ubound(agstrTblData,2)
		
			'svrログイン時のみ - 企業CDがﾌﾞﾚｲｸしたら企業名ﾍｯﾀﾞを表示する
			If CInt(apintFcKbn) = 3 Then
				If xTmpKigyoCd <> CStr(agstrTblData(4, aglngCnt)) Then %>
					<tr>
						<td colspan="2" class="sub_cell_header cell_left">
							<%=agstrTblData(5, aglngCnt)%>
						</td>
					</tr>
<%				End If
			End If 
			
			'ﾌﾞﾚｲｸ判定用企業CDの保存
			xTmpKigyoCd = CStr(agstrTblData(4, aglngCnt)) %>
			
		<tr>
			<!-- コード -->
			<td class="common_search_cell_field cell_right">
				<span class="forLinkText" 
					onclick="afOnClickSelected_CampaignLink('<%= agstrTblData(0,aglngCnt) %>','<%= agstrTblData(1,aglngCnt) %>','<%= agstrTblData(2,aglngCnt) %>','<%= agstrTblData(3,aglngCnt) %>','<%= agstrTblData(4,aglngCnt) %>');">
					<%= agstrTblData(0,aglngCnt)%>
				</span>				
			</td>
			<!-- 名称 -->
			<td class="common_search_cell_field cell_left">
				<span class="forLinkText" 
					onclick="afOnClickSelected_CampaignLink('<%= agstrTblData(0,aglngCnt) %>','<%= agstrTblData(1,aglngCnt) %>','<%= agstrTblData(2,aglngCnt) %>','<%= agstrTblData(3,aglngCnt) %>','<%= agstrTblData(4,aglngCnt) %>');">
					<%= agstrTblData(1,aglngCnt)%>
				</span>	
			</td>
		</tr>			

<%			
		'カウンタアップ
		aglngCnt = aglngCnt + 1
		
		Loop 
 %>
	</table>

</div>
<%
end sub
%>

<%
Sub asSearchErrorHTML(apintMsgCd,apstrDivNm)
'************************************************************************
'*  関数名　　: Sub asSearchErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成(エラー時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
Dim apstrMsg '表示ﾒｯｾｰｼﾞ

  select case apintMsgCd
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG
		apstrMsg = MSG_ERR001
		
	end select
%>

	<div id="<%= apstrDivNm%>">
	<table align="center" width="100%">
		<tr>
			<td class="forMessage" align="center"><font color="red"><%= apstrMsg%><font></td>
		</tr>
	</table>
	</div>
<%
end sub
%>