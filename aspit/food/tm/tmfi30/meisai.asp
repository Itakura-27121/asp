<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  機能概要        : 明細表示
'*  備考            :
'*  更新履歴　		: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->

<%


Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apintFcKbn				'処理IDの末尾(0:通常機能)


'前画面入力値
Dim apstrReqSelTenpoCd		'選択店舗CD

Dim apstrReqDate_F			'集計年月日(From)
Dim apstrReqDate_T			'集計年月日(To)

Dim apintDateKikan			'期間指定(1:単日 2:範囲指定)

Dim aplngCampaignCd			'キャンペーンコード

Dim apintTenpoKbn			'店舗区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSql                '明細取得用SQL


Dim agintHyoujiKensu	'表示件数
Dim agintKensakuHoukou  '前へ or 次へ

Dim agstrTblData()		'検索結果データ
Dim aglngRcdNum			'レコードナンバー
Dim aglngTotalData		'検索データ総数
Dim agstrResultFlg      '検索結果フラグ
Dim aglngCnt			'カウンタ

Const P_CON_NEXT = 1		'次へ
Const P_CON_PREV = 2		'前へ

Const P_CON_PHASE_SELECT_CAMPAIN = 4'キャンペーン選択時
Const P_CON_PHASE_SELECT_TENPO	= 5	'店舗選択時


Const P_CON_COL_CAMPAIGNCD = 0		'ｷｬﾝﾍﾟｰﾝCD
Const P_CON_COL_CAMPAIGNNM = 1		'ｷｬﾝﾍﾟｰﾝ名称
Const P_CON_COL_DATEFROM = 2		'開始日
Const P_CON_COL_DATETO = 3			'終了日
Const P_CON_COL_TENPOCD = 4			'店舗CD
Const P_CON_COL_TENPONM = 5			'店舗名称
Const P_CON_COL_MENUCNT = 6			'ﾒﾆｭｰ数
Const P_CON_COL_SANSHOTENPO = 7		'参照店舗CD


	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngLogonKigyoCd     = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrSessionID        = Session.SessionID
	apstrSysDate          = cfSetDatetime()
	apstrSvrUserId		  = Session("LogonId")					'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrTenpoCd		  = Trim(CStr(Session("wk_BrcCD")))		'店舗CD

	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------	
	apintTenpoKbn		= Request("tenpoKbn")						'店舗区分
	apintFcKbn			= Right(Trim(CStr(SESSION("PROCID"))), 1)	'処理IDの末尾(0:通常機能)
	apstrReqSelTenpoCd  = CStr(Request("selTenpoList"))				'選択店舗CD

	aplngCampaignCd = Clng(Request("CampaignCd"))

	apintDateKikan		= Request("rdoDateKikan")
	
	'集計期間
	apstrReqDate_F   = Request("YearF") & "/" & Request("MonthF") & "/" & Request("DayF")
	
	if (apintDateKikan = "1") then
	'単日
		apstrReqDate_T   = Request("YearF") & "/" & Request("MonthF") & "/" & Request("DayF")
	else
	'範囲
		apstrReqDate_T   = Request("YearT") & "/" & Request("MonthT") & "/" & Request("DayT")
	end if

	agintHyoujiKensu = CInt(Trim(CStr(Request("DispMaxCnt"))))

	'検索方向
	agintKensakuHoukou = CInt(Trim(CStr(Request("Houkou"))))
	
	'レコード番号
	aglngRcdNum = Clng(Trim(CStr(Request("RcdNumber"))))
	

	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------
	
	'明細取得SQL作成 & 実行
	if Not (afCreateSQL) then exit sub
		
	'明細作成
	Call asMakeMeisaiHTML
	
	


end sub
%>

<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Sub afCreateSQL() 
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
    apstrSQL = ""

    apstrSQL = apstrSQL & "SELECT "
	apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD, "
	apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝ名, "
	apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定.開始日, "
	apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定.終了日, "
	apstrSQL = apstrSQL & "店舗TBL.店舗CD, "
	apstrSQL = apstrSQL & "M_店舗.店舗名称, "
	apstrSQL = apstrSQL & "店舗TBL.設定ﾒﾆｭｰ数, "
	apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定.参照店舗CD "
	
	'【M_ｷｬﾝﾍﾟｰﾝ設定】
    apstrSQL = apstrSQL & "FROM M_ｷｬﾝﾍﾟｰﾝ設定 "

    
    '【M_ｷｬﾝﾍﾟｰﾝ設定詳細】
    apstrSQL = apstrSQL & "INNER JOIN ( "
    apstrSQL = apstrSQL & "	select 企業CD,店舗CD,ｷｬﾝﾍﾟｰﾝCD,count(ﾒﾆｭｰCD) 設定ﾒﾆｭｰ数 "
    apstrSQL = apstrSQL & " from M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
    apstrSQL = apstrSQL & " where 企業CD = " & aplngLogonKigyoCd 
    
    apstrSQL = apstrSQL & " group by 企業CD,店舗CD,ｷｬﾝﾍﾟｰﾝCD "
    apstrSQL = apstrSQL & " ) 店舗TBL "
    
    apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = 店舗TBL.企業CD "
    apstrSQL = apstrSQL & "AND M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = 店舗TBL.ｷｬﾝﾍﾟｰﾝCD "

	'【M_店舗】
    apstrSQL = apstrSQL & "LEFT JOIN M_店舗 "
	apstrSQL = apstrSQL & "ON  店舗TBL.企業CD = M_店舗.企業CD "
	apstrSQL = apstrSQL & "AND 店舗TBL.店舗CD = M_店舗.店舗CD "
    
	'【WHERE条件】
    apstrSQL = apstrSQL & "WHERE M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = " & aplngLogonKigyoCd
     
	'店舗マスタのサブクエリ
	apstrSQL = apstrSQL & " AND ( 店舗TBL.店舗CD in (select 店舗CD from ( "
	apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 0, "", aplngLogonKigyoCd, apstrReqSelTenpoCd)
	apstrSQL = apstrSQL & " ) WK_選択店舗 ) "
	apstrSQL = apstrSQL & "or 店舗TBL.店舗CD = 0 "
	apstrSQL = apstrSQL & ") "
	
	'店舗選択がある場合は、選択店舗のキャンペーンのみを抽出
	if (apstrReqSelTenpoCd <> "0" ) then
	
		apstrSQL = apstrSQL & " and M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD in ("
		apstrSQL = apstrSQL & "	  select ｷｬﾝﾍﾟｰﾝCD "
		apstrSQL = apstrSQL & "	  from M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
		apstrSQL = apstrSQL & "   where 企業CD = " & aplngLogonKigyoCd 
		apstrSQL = apstrSQL & "   and   店舗CD in (select 店舗CD from ( "
		apstrSQL = apstrSQL &     cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 0, "", aplngLogonKigyoCd, apstrReqSelTenpoCd)
		apstrSQL = apstrSQL & "   ) WK_選択店舗_2 ) "
		apstrSQL = apstrSQL & "   group by 企業CD,店舗CD,ｷｬﾝﾍﾟｰﾝCD "
		apstrSQL = apstrSQL & "   ) "
	
	end if
	
	
	'画面の検索条件追加
	'キャンペーンCD指定時のみ条件追加
	if (aplngCampaignCd <> 0) then
		apstrSQL = apstrSQL & " AND M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd 
	end if
	
	'キャンペーン期間
	'キャンペーンが始まってないもの以外
	apstrSQL = apstrSQL & " AND ( M_ｷｬﾝﾍﾟｰﾝ設定.開始日 NOT IN  "
	apstrSQL = apstrSQL & " ( select 開始日 from M_ｷｬﾝﾍﾟｰﾝ設定  "
    apstrSQL = apstrSQL & "	where 企業CD = " & aplngLogonKigyoCd
	'キャンペーンCD指定時のみ条件追加
	if (aplngCampaignCd <> 0) then
		apstrSQL = apstrSQL & " and M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd 
	end if    
    apstrSQL = apstrSQL & "	and   開始日 > '" & apstrReqDate_T & "')"
    
    'キャンペーンが終わっているもの以外
	apstrSQL = apstrSQL & " and ( M_ｷｬﾝﾍﾟｰﾝ設定.終了日 NOT IN  "
	apstrSQL = apstrSQL & " ( select 終了日 from M_ｷｬﾝﾍﾟｰﾝ設定  "
    apstrSQL = apstrSQL & "	where 企業CD = " & aplngLogonKigyoCd
    
	if (aplngCampaignCd <> 0) then
		apstrSQL = apstrSQL & " and M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd 
	end if     
 	
    apstrSQL = apstrSQL & "	and   終了日 < '" & apstrReqDate_F & "'))"
	apstrSQL = apstrSQL & ") "
	
	
 	apstrSQL = apstrSQL & " ORDER BY M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD,店舗TBL.店舗CD"


    'ページ条件付き検索データの取得
    agstrResultFlg = cfMkSearchTbl(apstrSQL, agintKensakuHoukou, agintHyoujiKensu, aglngRcdNum, aglngTotalData, agstrTblData, true)
    Select Case agstrResultFlg
   Case SQL_DATA_NONE,SQL_NG
    'データ無し処理
        Call asErrorHTML(agstrResultFlg)
       Call csOutputLogTxt(Err.Number, "afCreateSQL(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "tmfi30")
       Exit Function
    End Select


    afCreateSQL = True


End function
%>


<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

Dim xBGColor
Dim xDateF
Dim xDateT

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
	<form name="frmMeisai">
	

<!-- 明細部 -->

	<div id="divMeisaiTable">
	
	<br>
		<table width="700px" class="tbl_radius tbl_shadow tbl_center">
		<tr>

			<td align="center" width="20%">
				<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnPrevData" alt="前のデータ" class="img_button"
				 onclick="asjExecute(<% = P_CON_PREV %>,<% = aglngRcdNum %>);" style="visibility:<%=apblnBackBtn%>;" />
			</td>			
			
			<td width="60%" class="common_search_cell_header" style="text-align:center;">
				件数：<strong><%= aglngTotalData%></strong>件（
				<select size="1" onchange="asjMovePage(this.value);" id=select1 name=select1>
					<%For xIdx = 1 To xTotalPage%>
					<option value="<%= xIdx%>" <%If xIdx = xNowPage Then Response.Write("selected") End If%>><%= xIdx%></option>
					<%Next %>
				</select>
				 / <%= xTotalPage%>ページ）
			</td>			
			
			
			<td align="center" width="20%">
				<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnNextData" alt="次のデータ" class="img_button"
				 onclick="asjExecute(<% = P_CON_NEXT %>,<% = aglngRcdNum %>);" style="visibility:<%=apblnNextBtn%>;" />
			</td>
		
		<tr>
		</table>	
	
		<table width="700px" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<col width="80px" />
			<col width="200px" />
			<col width="150px" />
		</colgroup>
		
		<!-- タイトル部 -->
		<tr>
			<td class="cell_header cell_center">キャンペーンCD</td>
			<td class="cell_header cell_center">キャンペーン名</td>
			<td class="cell_header cell_center">キャンペーン期間</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">店舗CD</td>
			<td class="cell_header cell_center">店舗名</td>
			<td class="cell_header cell_center">設定メニュー数</td>
		</tr>

		<%for xIdx = 0 to UBound(agstrTblData, 2)%>
			
			<tr>
			
			<!-- 明細行 -->
			<%if (agstrTblData(P_CON_COL_TENPOCD, xIdx) = "0") then 
				xBGColor = "cell_field"
				xDateF = left(agstrTblData(P_CON_COL_DATEFROM, xIdx),4) & "年" & mid(agstrTblData(P_CON_COL_DATEFROM, xIdx),6,2) & "月" & right(agstrTblData(P_CON_COL_DATEFROM, xIdx),2) & "日"
				xDateT = left(agstrTblData(P_CON_COL_DATETO, xIdx),4) & "年" & mid(agstrTblData(P_CON_COL_DATETO, xIdx),6,2) & "月" & right(agstrTblData(P_CON_COL_DATETO, xIdx),2) & "日"
			
			%>
			<!-- ｷｬﾝﾍﾟｰﾝデータ -->
				<%if (apintTenpoKbn <> CON_TENPO) then '本部はリンク表示%>
					<!-- ｷｬﾝﾍﾟｰﾝCD -->
					<td class="<%=xBGColor%> cell_right">
						<span class="forLinkText" 
							onclick="afOnClickSelected_Link('<%=P_CON_PHASE_SELECT_CAMPAIN%>','<%= agstrTblData(P_CON_COL_CAMPAIGNCD, xIdx) %>',
															'<%= agstrTblData(P_CON_COL_CAMPAIGNNM, xIdx) %>',
															'<%= agstrTblData(P_CON_COL_DATEFROM, xIdx) %>',
															'<%= agstrTblData(P_CON_COL_DATETO, xIdx) %>',
															'<%= agstrTblData(P_CON_COL_SANSHOTENPO, xIdx) %>','');">
															
							<%= agstrTblData(P_CON_COL_CAMPAIGNCD, xIdx)%>
						</span>						
					</td>
					<!-- ｷｬﾝﾍﾟｰﾝ名称 -->
					<td class="<%=xBGColor%> cell_left">
						<span class="forLinkText" 
							onclick="afOnClickSelected_Link('<%=P_CON_PHASE_SELECT_CAMPAIN%>','<%= agstrTblData(P_CON_COL_CAMPAIGNCD, xIdx) %>',
															'<%= agstrTblData(P_CON_COL_CAMPAIGNNM, xIdx) %>',
															'<%= agstrTblData(P_CON_COL_DATEFROM, xIdx) %>',
															'<%= agstrTblData(P_CON_COL_DATETO, xIdx) %>',
															'<%= agstrTblData(P_CON_COL_SANSHOTENPO, xIdx) %>','');">

							<%= agstrTblData(P_CON_COL_CAMPAIGNNM, xIdx)%>
						</span>						
					</td>
				
				<%else '店舗ラベル表示%>

					<!-- ｷｬﾝﾍﾟｰﾝCD -->
					<td class="<%=xBGColor%> cell_right"><%=agstrTblData(P_CON_COL_CAMPAIGNCD, xIdx)%></td>
					<!-- ｷｬﾝﾍﾟｰﾝ名称 -->
					<td class="<%=xBGColor%> cell_left"><%=agstrTblData(P_CON_COL_CAMPAIGNNM, xIdx)%></td>

				<%end if%>
				
				<!-- 開始日～ 終了日-->
				<td class="<%=xBGColor%> cell_center"><%=xDateF%>～<%=xDateT%></td>
			<%else 
				xBGColor = "cell_field_even"	'黄色 
			%>
			<!-- 店舗データ -->
				
				<!-- 店舗CD -->
				<td class="<%=xBGColor%> cell_right">
					<span class="forLinkText" 
						onclick="afOnClickSelected_Link('<%=P_CON_PHASE_SELECT_TENPO%>','<%= agstrTblData(P_CON_COL_CAMPAIGNCD, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_CAMPAIGNNM, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_DATEFROM, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_DATETO, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_TENPOCD, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_TENPONM, xIdx) %>');">
							
						<%= agstrTblData(P_CON_COL_TENPOCD, xIdx)%>
					</span>				
				</td>
				
				<!-- 店舗名称 -->
				<td class="<%=xBGColor%> cell_left">
					<span class="forLinkText" 
						onclick="afOnClickSelected_Link('<%=P_CON_PHASE_SELECT_TENPO%>','<%= agstrTblData(P_CON_COL_CAMPAIGNCD, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_CAMPAIGNNM, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_DATEFROM, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_DATETO, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_TENPOCD, xIdx) %>',
														'<%= agstrTblData(P_CON_COL_TENPONM, xIdx) %>');">

						<%= agstrTblData(P_CON_COL_TENPONM, xIdx)%>
					</span>				
				</td>
				
				<!-- ﾒﾆｭｰ数 -->
				<td class="<%=xBGColor%> cell_right"><%=agstrTblData(P_CON_COL_MENUCNT, xIdx)%></td>
				
			
			<%end if %>
			
			</tr>
			
		<% next %> 

		</table>
	</div>
</form>

<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
	case else
	'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select


	'HTML作成
%>
<body>
    <form name="frmMeisai">
    <div id="divMeisaiTable">
	
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>
	</div>
  </form>

<%	

end sub
%>
