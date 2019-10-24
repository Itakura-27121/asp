<!-- crw.asp -->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　		: Rev12.5.01 新規作成 by 佐藤
'*  　　　　　　　　: Rev 12.8.24 SVR時の帳票表示バグの修正＆SVR時のｷｬﾝﾍﾟｰﾝ名称表示の修正 by 神田
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************

%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<%

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<%

'ページ遷移時Wk抽出条件
Dim apstrSelectSysDate      'Wk作成日時

Dim apstrPgID				'TER090;通常 TER091;FCｼﾞｰ TER092;FCｻﾞｰ TER093;SVR

Dim apintErrCd				'エラーコード
Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付(帳票作成日付)
Dim apintFcKbn				'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)

'前画面入力値
Dim apstrReqSelKigyoCd		'選択企業CD(0:選択無し その他:選択企業CD)
Dim apstrReqSelTenpoCd		'選択店舗CD(NOSELECT:選択なし、その他:選択店舗CDのCSV)

Dim apstrReqDate_F			'集計年月日(From)
Dim apstrReqDate_T			'集計年月日(To)
Dim apstrDispReqDate_F		'集計年月日(From)表示用
Dim apstrDispReqDate_T		'集計年月日(To)表示用

Dim apintPattern			'出力パターン(0:店舗/メニュー 1:メニュー/店舗 2:メニュー計)
Dim apintDateKikan			'期間指定(1:単日 2:範囲指定)

Dim aplngCampaignCd			'キャンペーンコード
Dim apstrCampaignNm			'キャンペーン名

Dim apstrCampaignDate_F		'キャンペーン年月日(From)
Dim apstrCampaignDate_T		'キャンペーン年月日(To)

Dim apstrDispCampaignDate_F	'キャンペーン年月日(From)表示用
Dim apstrDispCampaignDate_T	'キャンペーン年月日(To)表示用


Dim apstrMeisaiData()       '明細表示用取得データ
Dim apintTenpoKbn			'店舗区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSql                '明細取得用SQL
Dim apintWkCreate
Dim apHeaderDispFlg         '明細作成時、ヘッダ部分を表示するか否か
Dim apstrBaseDate			'基点日
Dim apintDispMode           '表示モード【1:検索実行 2:プレビュー】

Const P_CON_COL_CAMPAIGNCD = 0		'ｷｬﾝﾍﾟｰﾝCD
Const P_CON_COL_CAMPAIGNNM = 1		'ｷｬﾝﾍﾟｰﾝ名称
Const P_CON_COL_SUMDATE = 2			'集計期間
Const P_CON_COL_CAMPAIGNDATE = 3	'ｷｬﾝﾍﾟｰﾝ期間
Const P_CON_COL_TENPOCD = 4			'店舗CD
Const P_CON_COL_TENPONM = 5			'店舗名称
Const P_CON_COL_MENUCD = 6			'ﾒﾆｭｰCD
Const P_CON_COL_MENUNM = 7			'ﾒﾆｭｰ名称
Const P_CON_COL_TANKA = 8			'単価
Const P_CON_COL_SURYO = 9			'数量
Const P_CON_COL_KINGAKU = 10		'金額
Const P_CON_COL_HANBAISU = 11		'目標販売数
Const P_CON_COL_TASSEIRITSU = 12	'達成率
Const P_CON_COL_KYAKUSU = 13		'期間客数
Const P_CON_COL_SOURIAGE = 14		'期間総売上
Const P_CON_COL_KOSEIHI = 15		'構成比


	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************

	'----------------------------------------------
	'　セッションチェック
	'----------------------------------------------
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	Set objBASP = Server.CreateObject("BASP21")

	'----------------------------------------------
	'　画面情報　取得
	'----------------------------------------------
	apintDispMode    = Request("dispMode")          '表示モード【1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ】
	apintWkCreate    = Request("wkCreateFlg")       'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
	apstrSelectSysDate = Request("wkCreateDate")    'Wk作成日付

	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngLogonKigyoCd     = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrSessionID        = Session.SessionID
	apstrSysDate          = cfSetDatetime()
	apstrSvrUserId		  = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrTenpoCd		  = Trim(CStr(Session("wk_BrcCD")))		'店舗CD


	'----------------------------------------------
	'　前画面からの引継値を取得
	'----------------------------------------------	
	apintTenpoKbn		= Request("tenpoKbn")					'店舗区分

	apintFcKbn			= Right(Trim(CStr(SESSION("PROCID"))), 1)	'処理IDの末尾(0:通常機能 1:FCｼﾞｰ機能 2:FCｻﾞｰ機能 3SVR機能)
	apstrPgID			= Trim(CStr(SESSION("PROCID")))
	
	apstrReqSelKigyoCd  = CStr(Request("hidReqKigyoCd"))	'選択企業CD
	apstrReqSelTenpoCd  = CStr(Request("selTenpoList"))	'選択店舗CD

	
	aplngCampaignCd		= Request("CampaignCd")
	apstrCampaignNm		= objBASP.Base64(Trim(CStr(Request("CampaignNm"))), 5)
	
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
	
	apstrDispReqDate_F = Request("YearF") & "年" & Request("MonthF") & "月" & Request("DayF") & "日"
	apstrDispReqDate_T = Request("YearT") & "年" & Request("MonthT") & "月" & Request("DayT") & "日"
	
	'キャンペーン期間
	apstrCampaignDate_F = Request("CampaignDateF")
	apstrCampaignDate_T = Request("CampaignDateT")

	apstrDispCampaignDate_F = left(apstrCampaignDate_F,4) & "年" & mid(apstrCampaignDate_F,6,2) & "月" & right(apstrCampaignDate_F,2) & "日"
	apstrDispCampaignDate_T = left(apstrCampaignDate_T,4) & "年" & mid(apstrCampaignDate_T,6,2) & "月" & right(apstrCampaignDate_T,2) & "日"

	'出力パターン
	apintPattern = Request("rdoPattern")
	
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub
	
	if cstr(apstrSelectSysDate) <> "" then
		'引継時は引継日付を入れる
		apstrSysDate = apstrSelectSysDate
	end if
	
	apHeaderDispFlg = false							'明細ヘッダ非表示
	
	
	'----------------------------------------------
	'画面出力準備
	'----------------------------------------------


	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if
	

	'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
	if cint(apintWkCreate) = 1 then
		
        'ワークテーブルのデータ作成
        If afMakeWk() = False Then
            Exit Sub
        End If
        
	end if
	

	'----------------------------------------------
	'　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	'----------------------------------------------
	
	if cint(apintDispMode) = 1 then

		'明細の検索部表示ﾌﾗｸﾞON
		apHeaderDispFlg = true
		
	end if
	
	
	'明細取得SQL作成 & 実行
	if Not (afCreateSQL) then exit sub

	
	if cint(apintDispMode) = 1 then
	'【1：明細表示】
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		
		'明細作成
		Call asMakeMeisaiHTML
	else
	'【2：帳票表示】
		if Not(afOpenReportHTML) then exit sub
	end if
end sub
%>


<%
function afMakeWk()
'************************************************************************
'*  関数名　　: function afMakeWk() 
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************

'帳票表示設定用-sta
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoCD_R
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
'帳票表示設定用-end
dim xTemp
dim strWhereDate

Dim xInsertItem
Dim xGroupBy
Dim xSetectItem
Dim xSetectItem_sum
Dim xFrom_Where
Dim xSelectMenu_wk
Dim xSql_wk

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

    afMakeWk = False


    '----------------------------------------------
    '　帳票表示設定を取得
    '----------------------------------------------
    If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "M_ｷｬﾝﾍﾟｰﾝ設定詳細", "企業CD", "店舗CD" _
                        , xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
                        , xstrItemTenpoNM, false) Then
        'エラー
        Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):帳票表示設定取得エラー(" & Err.Description & ")", "Error", Session("PROCID"))
        Call asErrorHTML(SQL_NG)
        Exit Function
    End If



    '帳票用データ抽出 → ワークテーブルへINSERT

	'-----SQL共通化-----
 	strWhereDate = "where  売上日 >='" & apstrReqDate_F & "' and 売上日 <='" & apstrReqDate_T & "' "
	
	'＜INSERT項目＞
	xInsertItem = ""
    xInsertItem = xInsertItem & "INSERT INTO SVA_ｷｬﾝﾍﾟｰﾝ商品集計表 "
    xInsertItem = xInsertItem & "(SESSIONID, "
    xInsertItem = xInsertItem & "作成日時, "
    xInsertItem = xInsertItem & "企業CD, "
    xInsertItem = xInsertItem & "企業CDL, "
    xInsertItem = xInsertItem & "企業名称L, "
    xInsertItem = xInsertItem & "企業名称R, "
    xInsertItem = xInsertItem & "集計期間, "
    xInsertItem = xInsertItem & "ｷｬﾝﾍﾟｰﾝCD, "
    xInsertItem = xInsertItem & "ｷｬﾝﾍﾟｰﾝ名称, "
    xInsertItem = xInsertItem & "ｷｬﾝﾍﾟｰﾝ期間, "
    
    xInsertItem = xInsertItem & "店舗CD, "
    xInsertItem = xInsertItem & "店舗名称, "
    xInsertItem = xInsertItem & "ﾒﾆｭｰCD, "
    xInsertItem = xInsertItem & "ﾒﾆｭｰ名称, "
    
    xInsertItem = xInsertItem & "単価, "
    xInsertItem = xInsertItem & "数量, "
    xInsertItem = xInsertItem & "金額, "
    xInsertItem = xInsertItem & "目標販売数, "
    xInsertItem = xInsertItem & "達成率, "
    xInsertItem = xInsertItem & "期間客数, "
    xInsertItem = xInsertItem & "期間総売上, "
    xInsertItem = xInsertItem & "構成比 "
    xInsertItem = xInsertItem & ") "
    
	'＜SELECT項目＞
	xSetectItem = xSetectItem & "SELECT "
	xSetectItem = xSetectItem & "SESSIONID, "
	xSetectItem = xSetectItem & "作成日時, "
	xSetectItem = xSetectItem & "企業CD, "
	xSetectItem = xSetectItem & "企業CDL, "
	xSetectItem = xSetectItem & "企業名称L, "
	xSetectItem = xSetectItem & "企業名称R, "
	xSetectItem = xSetectItem & "集計期間, "
	xSetectItem = xSetectItem & "ｷｬﾝﾍﾟｰﾝCD, "
	xSetectItem = xSetectItem & "ｷｬﾝﾍﾟｰﾝ名称, "
	xSetectItem = xSetectItem & "ｷｬﾝﾍﾟｰﾝ期間, "
	
	'＜SELEC項目(SUM)＞
	xSetectItem_sum = xSetectItem_sum & "0, "				'単価
	xSetectItem_sum = xSetectItem_sum & "sum(数量), "
	xSetectItem_sum = xSetectItem_sum & "sum(金額), "
	xSetectItem_sum = xSetectItem_sum & "sum(目標販売数), "
	xSetectItem_sum = xSetectItem_sum & "case when sum(目標販売数) = 0 then 0 "	'達成率
	xSetectItem_sum = xSetectItem_sum & "else round((sum(数量) / sum(目標販売数) * 100),1) end , "


	'＜テーブルとWhere条件＞
	xFrom_Where = xFrom_Where & "FROM  SVA_ｷｬﾝﾍﾟｰﾝ商品集計表 "
	xFrom_Where = xFrom_Where & "WHERE SESSIONID = '" & apstrSessionID & "' "
	xFrom_Where = xFrom_Where & "AND 作成日時 = '" & apstrSysDate & "' "
	
	
	'＜GROUP BY項目＞
	xGroupBy = xGroupBy & "GROUP BY "
	xGroupBy = xGroupBy & "SESSIONID "
	xGroupBy = xGroupBy & ",作成日時 "
	xGroupBy = xGroupBy & ",企業CD "
	xGroupBy = xGroupBy & ",企業CDL "
	xGroupBy = xGroupBy & ",企業名称L "
	xGroupBy = xGroupBy & ",企業名称R "
	xGroupBy = xGroupBy & ",集計期間 "
	xGroupBy = xGroupBy & ",ｷｬﾝﾍﾟｰﾝCD "
	xGroupBy = xGroupBy & ",ｷｬﾝﾍﾟｰﾝ名称 "
	xGroupBy = xGroupBy & ",ｷｬﾝﾍﾟｰﾝ期間 "    
   '-----SQL共通化-----
   
   
	'◆INSERT◆
	'apstrSQL = xInsertItem
	
	'メニュー計の時だけさらに集計が必要
	if (apintPattern = "2") then

		'SELECT
        xSelectMenu_wk = xSetectItem
   
		xSelectMenu_wk = xSelectMenu_wk & "9999 as 店舗CD, "
		xSelectMenu_wk = xSelectMenu_wk & "'' as 店舗名称, "'店舗名称
		xSelectMenu_wk = xSelectMenu_wk & "ﾒﾆｭｰCD, "
		xSelectMenu_wk = xSelectMenu_wk & "max(ﾒﾆｭｰ名称) as ﾒﾆｭｰ名称, "
   

		'単価
		xSelectMenu_wk = xSelectMenu_wk & "case when sum(数量) = 0 then 0 "	
		xSelectMenu_wk = xSelectMenu_wk & "else round((sum(金額) / sum(数量)),0) end 単価, "
		xSelectMenu_wk = xSelectMenu_wk & "sum(数量) 数量, "
		xSelectMenu_wk = xSelectMenu_wk & "sum(金額) 金額, "
		xSelectMenu_wk = xSelectMenu_wk & "sum(目標販売数) 目標販売数, "
		
		'達成率
		xSelectMenu_wk = xSelectMenu_wk & "case when sum(目標販売数) = 0 then 0 "	
		xSelectMenu_wk = xSelectMenu_wk & "else round((sum(数量) / sum(目標販売数) * 100),1) end 達成率, "
		
		xSelectMenu_wk = xSelectMenu_wk & "sum(客数) 客数, "
		xSelectMenu_wk = xSelectMenu_wk & "sum(期間総売上) 期間総売上, "
	
		'構成比
		xSelectMenu_wk = xSelectMenu_wk & "case when sum(期間総売上) = 0 then 0 "	
		xSelectMenu_wk = xSelectMenu_wk & "else round((sum(金額) / sum(期間総売上) * 100),1) end 構成比 "
	
		xSelectMenu_wk = xSelectMenu_wk & "FROM ( "	
	
	end if
   
	'◆SELECT◆
	apstrSQL = apstrSQL & "SELECT '" & apstrSessionID & "' as SESSIONID, "
    apstrSQL = apstrSQL & "'" & apstrSysDate & "' as 作成日時, "
    apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD as 企業CD, "
    apstrSQL = apstrSQL & xstrItemKigyoCD_L & " as 企業CDL, "
    apstrSQL = apstrSQL & xstrItemKigyoNM_L & " as 企業名称L, "
    apstrSQL = apstrSQL & xstrItemKigyoDisp_R & " as 企業名称R, "
    
    '集計期間
    if (apintDateKikan = "1") then
    '単日
		apstrSQL = apstrSQL & "'" & apstrDispReqDate_F & "' as 集計期間,"  
    else
    '範囲
		apstrSQL = apstrSQL & "'" & apstrDispReqDate_F & "～" & apstrDispReqDate_T & "' as 集計期間,"  
    end if
    
    apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD, "
    'ｷｬﾝﾍﾟｰﾝ名の設定 Rev 12.8.24
    If CInt(apintFcKbn) <> 3 Then
		'本部・店舗・ジー・ザー の場合は、「ｷｬﾝﾍﾟｰﾝ名」
		apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝ名 as ｷｬﾝﾍﾟｰﾝ名称, "
    Else
		'SVR の場合は、「ｷｬﾝﾍﾟｰﾝ名 + (企業名)」※ただし、ログイン企業のｷｬﾝﾍﾟｰﾝ名の場合は企業名無し
		apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝ名 + "
		apstrSQL = apstrSQL & "  CASE WHEN M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = " & aplngLogonKigyoCd & " THEN '' "
		apstrSQL = apstrSQL & "       ELSE ' (' + M_企業.企業略称 + ')' END "
		apstrSQL = apstrSQL & " AS ｷｬﾝﾍﾟｰﾝ名称, "
    End If
	
	'キャンペーン期間
    apstrSQL = apstrSQL & "'" & apstrDispCampaignDate_F & "～" & apstrDispCampaignDate_T & "' as ｷｬﾝﾍﾟｰﾝ期間," 
    
    apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD, "
    apstrSQL = apstrSQL & xstrItemTenpoNM & " as 店舗名称 , "
    
    apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD, "
    
    'ﾒﾆｭｰ名称 ⇒ 実績がない場合はM_店舗ﾒﾆｭｰ(またはM_ﾒﾆｭｰ)より取得する
    'apstrSQL = apstrSQL & "wk_日別ﾒﾆｭｰF.ﾒﾆｭｰ名称, "
    apstrSQL = apstrSQL & " CASE WHEN wk_日別ﾒﾆｭｰF.ﾒﾆｭｰ名称 IS NOT NULL THEN wk_日別ﾒﾆｭｰF.ﾒﾆｭｰ名称 "
    apstrSQL = apstrSQL & "      ELSE CASE WHEN M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 IS NOT NULL THEN M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 "
    apstrSQL = apstrSQL & "			       ELSE M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 "
    apstrSQL = apstrSQL & "			  END "
    apstrSQL = apstrSQL & "	END as ﾒﾆｭｰ名称, "

	'単価
    apstrSQL = apstrSQL & "ISNULL(round(wk_日別ﾒﾆｭｰF.売価金額 / wk_日別ﾒﾆｭｰF.数量,0),0) as 単価, "
    apstrSQL = apstrSQL & "ISNULL(wk_日別ﾒﾆｭｰF.数量,0) as 数量, "
    apstrSQL = apstrSQL & "ISNULL(wk_日別ﾒﾆｭｰF.売価金額,0) as 金額, "
   
    apstrSQL = apstrSQL & "ISNULL(M_ｷｬﾝﾍﾟｰﾝ設定詳細.目標販売数,0) as 目標販売数, "
    
    '達成率
    apstrSQL = apstrSQL & "ISNULL(round((wk_日別ﾒﾆｭｰF.数量 / NULLIF(M_ｷｬﾝﾍﾟｰﾝ設定詳細.目標販売数,0) * 100),1),0) as 達成率, "
    
    apstrSQL = apstrSQL & "ISNULL(wk_日別売上F.客数,0) as 客数, "
    
    '期間総売上
    apstrSQL = apstrSQL & "case 分析金額 "
    apstrSQL = apstrSQL & "when 0 then ISNULL(wk_日別売上F.総売上,0) + ISNULL(wk_日別売上F.消費税,0) "
    apstrSQL = apstrSQL & "when 1 then ISNULL(wk_日別売上F.総売上,0) "
    apstrSQL = apstrSQL & "when 2 then ISNULL(wk_日別売上F.純売上,0) + ISNULL(wk_日別売上F.消費税,0) "
    apstrSQL = apstrSQL & "when 3 then ISNULL(wk_日別売上F.純売上,0) "
    apstrSQL = apstrSQL & "else 0 "
    apstrSQL = apstrSQL & "end as 期間総売上, "
    
    '構成比
    apstrSQL = apstrSQL & "case 分析金額 "
    apstrSQL = apstrSQL & "when 0 then ISNULL(round((wk_日別ﾒﾆｭｰF.売価金額 / (wk_日別売上F.総売上 + wk_日別売上F.消費税) * 100),1),0) "
    apstrSQL = apstrSQL & "when 1 then ISNULL(round((wk_日別ﾒﾆｭｰF.売価金額 / (wk_日別売上F.総売上) * 100),1),0) "
    apstrSQL = apstrSQL & "when 2 then ISNULL(round((wk_日別ﾒﾆｭｰF.売価金額 / (wk_日別売上F.純売上 + wk_日別売上F.消費税) * 100),1),0) "
    apstrSQL = apstrSQL & "when 3 then ISNULL(round((wk_日別ﾒﾆｭｰF.売価金額 / (wk_日別売上F.純売上) * 100),1),0) "
    apstrSQL = apstrSQL & "end as 構成比 "
    
    '◆FROM◆
    '【M_ｷｬﾝﾍﾟｰﾝ設定】
    apstrSQL = apstrSQL & "FROM  M_ｷｬﾝﾍﾟｰﾝ設定 "

	'【M_ｷｬﾝﾍﾟｰﾝ設定詳細】
    apstrSQL = apstrSQL & "INNER JOIN M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
 
	apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD "
	apstrSQL = apstrSQL & "And M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD "
	
	'店舗マスタJOIN(M_ﾒﾆｭｰを業態CDで紐付けるため)
	apstrSQL = apstrSQL & " INNER JOIN M_店舗 ON "
	apstrSQL = apstrSQL & "  M_店舗.企業CD = M_ｷｬﾝﾍﾟｰﾝ設定.企業CD AND M_店舗.店舗CD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD "
	
	'店舗マスタのサブクエリ
	apstrSQL = apstrSQL & " INNER JOIN ( "
	apstrSQL = apstrSQL &   cfGetSelectedTenpoSubQuery(apintFcKbn, aplngLogonKigyoCd, apstrSvrUserId, 0, "", apstrReqSelKigyoCd, apstrReqSelTenpoCd)
	apstrSQL = apstrSQL & " ) WK_選択店舗 "
	apstrSQL = apstrSQL & " ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = WK_選択店舗.企業CD "
	apstrSQL = apstrSQL & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = WK_選択店舗.店舗CD "
	
	'【A_日別ﾒﾆｭｰF】
    apstrSQL = apstrSQL & " LEFT JOIN  "
    apstrSQL = apstrSQL & " ( select 企業CD,店舗CD,ﾒﾆｭｰCD,max(ﾒﾆｭｰ名称) as ﾒﾆｭｰ名称,sum(数量) as 数量,sum(売価金額) as 売価金額 from  "
	apstrSQL = apstrSQL & cfGetJissekiDataSubQuery("A_日別ﾒﾆｭｰF",apstrReqDate_F,apstrReqDate_T,apintFcKbn,aplngLogonKigyoCd,apstrSvrUserId,0,apstrReqSelKigyoCd,apstrReqSelTenpoCd,strWhereDate,false)
    apstrSQL = apstrSQL & " group by  企業CD,店舗CD,ﾒﾆｭｰCD "   
    apstrSQL = apstrSQL & " ) wk_日別ﾒﾆｭｰF "

    apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = wk_日別ﾒﾆｭｰF.企業CD "
    apstrSQL = apstrSQL & "And M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = wk_日別ﾒﾆｭｰF.店舗CD "
    apstrSQL = apstrSQL & "And M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD = wk_日別ﾒﾆｭｰF.ﾒﾆｭｰCD "

	'【A_日別売上F】
    apstrSQL = apstrSQL & "LEFT JOIN  "
    apstrSQL = apstrSQL & " ( select 企業CD,店舗CD,sum(客数) as 客数,sum(総売上) as 総売上,sum(純売上) as 純売上,sum(消費税) as 消費税 from  "
	apstrSQL = apstrSQL & cfGetJissekiDataSubQuery("A_日別売上F",apstrReqDate_F,apstrReqDate_T,apintFcKbn,aplngLogonKigyoCd,apstrSvrUserId,0,apstrReqSelKigyoCd,apstrReqSelTenpoCd,strWhereDate,false)
    apstrSQL = apstrSQL & " group by 企業CD,店舗CD "
    apstrSQL = apstrSQL & " ) wk_日別売上F "

    apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = wk_日別売上F.企業CD "
    apstrSQL = apstrSQL & "And M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = wk_日別売上F.店舗CD "
	
	'【M_売上基本】
    apstrSQL = apstrSQL & "LEFT JOIN  M_売上基本 "
    apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = M_売上基本.企業CD "
    
    '【M_店舗ﾒﾆｭｰ】
    apstrSQL = apstrSQL & "LEFT JOIN  ( "
    apstrSQL = apstrSQL & "  SELECT 企業CD, 店舗CD, ﾒﾆｭｰCD "
    apstrSQL = apstrSQL & "        ,CASE WHEN 新予約日 <= '" & apstrCampaignDate_F & "' THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END as ﾒﾆｭｰ名称 "
    apstrSQL = apstrSQL & "  FROM M_店舗ﾒﾆｭｰ " 
    apstrSQL = apstrSQL & " ) M_店舗ﾒﾆｭｰ ON "
    apstrSQL = apstrSQL & "      M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = M_店舗ﾒﾆｭｰ.企業CD "
	apstrSQL = apstrSQL & "  AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
	apstrSQL = apstrSQL & "  AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
	
	'【M_ﾒﾆｭｰ】
    apstrSQL = apstrSQL & "LEFT JOIN  ( "
    apstrSQL = apstrSQL & "  SELECT 企業CD, 業態CD, ﾒﾆｭｰCD "
    apstrSQL = apstrSQL & "        ,CASE WHEN 新予約日 <= '" & apstrCampaignDate_F & "' THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 END as ﾒﾆｭｰ名称 "
    apstrSQL = apstrSQL & "  FROM M_ﾒﾆｭｰ " 
    apstrSQL = apstrSQL & " ) M_ﾒﾆｭｰ ON "
    apstrSQL = apstrSQL & "      M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = M_ﾒﾆｭｰ.企業CD "
	apstrSQL = apstrSQL & "  AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD = M_ﾒﾆｭｰ.ﾒﾆｭｰCD "
	apstrSQL = apstrSQL & "  AND M_店舗.業態CD = M_ﾒﾆｭｰ.業態CD "

	'【M_ﾒﾆｭｰ】
    apstrSQL = apstrSQL & "LEFT JOIN M_企業 "
    apstrSQL = apstrSQL & "  ON M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = M_企業.企業CD "

	'【帳票設定SQL】
    apstrSQL = apstrSQL & xstrJoinSql
    
    '◆WHERE◆
    apstrSQL = apstrSQL & " WHERE M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = " & apstrReqSelKigyoCd
    apstrSQL = apstrSQL & " And   M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd 
  
	if (apintTenpoKbn <>"1") then
	'店舗起動の場合は店舗条件を付ける
		apstrSQL = apstrSQL & " And	 M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = " & apstrTenpoCd
	end if
	

	'メニュー計の時だけさらに集計が必要
	if (apintPattern = "2") then

		'メニュー計用にSQLをセット
		xSql_wk = apstrSQL	

	
 		apstrSQL = apstrSQL & " ) as WK_ﾒﾆｭｰ "
 		
 		'GroupBy
        apstrSQL = apstrSQL & xGroupBy
		
		apstrSQL = apstrSQL & ",ﾒﾆｭｰCD "
		
	
		'メニュー計用のSelect
		apstrSQL = xSelectMenu_wk & apstrSQL
		
		
	end if
	
	
	apstrSQL = xInsertItem & apstrSQL
	
	
	if cfExecSql(apstrSQL) = false then 
        Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
        Call asErrorHTML(SQL_NG)
        Exit Function
    End If
	
	'ワークテーブル作成データの存在チェック
	apstrSQL = "select 企業CD from SVA_ｷｬﾝﾍﾟｰﾝ商品集計表 "
	apstrSQL = apstrSQL & "where SESSIONID  = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "'"

	Select Case cfGetSearchData(apstrSQL,xTemp,false)
    Case SQL_DATA_NONE
        '該当データ無し時
        Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    End Select



'------合計行のデータ追加------

	'グループごとの合計行を追加
	if (apintPattern = "0") then
	'店舗/メニュー
	
		'■グループ合計行を追加
		'◆INSERT
		apstrSQL = xInsertItem
		
		'◆SELECT
		apstrSQL = apstrSQL & xSetectItem
		
		apstrSQL = apstrSQL & "店舗CD, "
		apstrSQL = apstrSQL & "店舗名称, "
		apstrSQL = apstrSQL & "'ZZZZZZZZZZZZZZZZZZZZ', "	'ﾒﾆｭｰCD
		apstrSQL = apstrSQL & "'', "			'ﾒﾆｭｰ名称
		
		apstrSQL = apstrSQL & xSetectItem_sum
		
		apstrSQL = apstrSQL & "期間客数, "
		apstrSQL = apstrSQL & "期間総売上, "
		
		'構成比
		apstrSQL = apstrSQL & "case when 期間総売上 = 0 then 0 "	
		apstrSQL = apstrSQL & "else round((sum(金額) / 期間総売上 * 100),1) end  "

		'◆FROM/WHERE
		'【SVA_ｷｬﾝﾍﾟｰﾝ商品集計表】
		apstrSQL = apstrSQL & xFrom_Where
		
		'◆GROUPBY
        apstrSQL = apstrSQL & xGroupBy
  
		apstrSQL = apstrSQL & ",店舗CD "
        apstrSQL = apstrSQL & ",店舗名称 "
        apstrSQL = apstrSQL & ",期間客数 "
        apstrSQL = apstrSQL & ",期間総売上 "
		

		if cfExecSql(apstrSQL) = false then 
		    Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
		    Call asErrorHTML(SQL_NG)
		    Exit Function
		End If
    	
    	
		'■キャンペーン合計行を追加
		'◆INSERT
		apstrSQL = xInsertItem
		
		'◆SESLECT
		apstrSQL = apstrSQL & xSetectItem		
		
		apstrSQL = apstrSQL & "9999, "			'店舗CD
		apstrSQL = apstrSQL & "'', "
		apstrSQL = apstrSQL & "'ZZZZZZZZZZZZZZZZZZZZ', "	'ﾒﾆｭｰCD
		apstrSQL = apstrSQL & "'', "			'ﾒﾆｭｰ名称

		apstrSQL = apstrSQL & xSetectItem_sum
		
		apstrSQL = apstrSQL & "sum(期間客数), "
		apstrSQL = apstrSQL & "sum(期間総売上), "
		
		'構成比
		apstrSQL = apstrSQL & "case when sum(期間総売上) = 0 then 0 "	
		apstrSQL = apstrSQL & "else round((sum(金額) / sum(期間総売上) * 100),1) end  "
	
		'◆FROM/WHERE
		'【SVA_ｷｬﾝﾍﾟｰﾝ商品集計表】
		apstrSQL = apstrSQL & xFrom_Where
		apstrSQL = apstrSQL & "AND ﾒﾆｭｰCD = 'ZZZZZZZZZZZZZZZZZZZZ' "
		
		'◆GROUPBY
		apstrSQL = apstrSQL & xGroupBy
		
		if cfExecSql(apstrSQL) = false then 
		    Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
		    Call asErrorHTML(SQL_NG)
		    Exit Function
		End If
		
	
	elseif (apintPattern = "1") then
	'メニュー/店舗
	
		'■グループ合計行を追加
		'◆INSERT
		apstrSQL = xInsertItem
		
		'◆SESLECT
		apstrSQL = apstrSQL & xSetectItem
		
		apstrSQL = apstrSQL & "9999, "
		apstrSQL = apstrSQL & "'', "
		apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "			'ﾒﾆｭｰCD
		apstrSQL = apstrSQL & "max(ﾒﾆｭｰ名称), "		'ﾒﾆｭｰ名称
		
		apstrSQL = apstrSQL & xSetectItem_sum
		
		apstrSQL = apstrSQL & "sum(期間客数), "
		apstrSQL = apstrSQL & "sum(期間総売上), "
		
		'構成比
		apstrSQL = apstrSQL & "case when sum(期間総売上) = 0 then 0 "	
		apstrSQL = apstrSQL & "else round((sum(金額) / sum(期間総売上) * 100),1) end  "

		'◆FROM/WHERE
		'【SVA_ｷｬﾝﾍﾟｰﾝ商品集計表】
		apstrSQL = apstrSQL & xFrom_Where

		'◆GROUPBY
        apstrSQL = apstrSQL & xGroupBy
        
        apstrSQL = apstrSQL & ",ﾒﾆｭｰCD "

		if cfExecSql(apstrSQL) = false then 
		    Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
		    Call asErrorHTML(SQL_NG)
		    Exit Function
		End If	

		'■キャンペーン合計行を追加
		'◆INSERT
		apstrSQL = xInsertItem

		'◆SESLECT
		apstrSQL = apstrSQL & xSetectItem
		
		apstrSQL = apstrSQL & "9999, "	'店舗CD
		apstrSQL = apstrSQL & "'', "
		apstrSQL = apstrSQL & "'ZZZZZZZZZZZZZZZZZZZZ', "	'ﾒﾆｭｰCD
		apstrSQL = apstrSQL & "'', "			'ﾒﾆｭｰ名称
		
		apstrSQL = apstrSQL & xSetectItem_sum

		apstrSQL = apstrSQL & "sum(期間客数), "
		apstrSQL = apstrSQL & "sum(期間総売上), "
   
		'構成比
		apstrSQL = apstrSQL & "case when sum(期間総売上) = 0 then 0 "	
		apstrSQL = apstrSQL & "else round((sum(金額) / sum(期間総売上) * 100),1) end  "

		'◆FROM
		apstrSQL = apstrSQL & "FROM ( "

		'◆SESLECT
		apstrSQL = apstrSQL & xSetectItem
		
		apstrSQL = apstrSQL & "9999 as 店舗CD, "	'店舗CD
		apstrSQL = apstrSQL & "'' as 店舗名称, "
		apstrSQL = apstrSQL & "'ZZZZZZZZZZZZZZZZZZZZ' as ﾒﾆｭｰCD, "	'ﾒﾆｭｰCD
		apstrSQL = apstrSQL & "'' as ﾒﾆｭｰ名称, "		'ﾒﾆｭｰ名称
		
		apstrSQL = apstrSQL & "0 as 単価, "				'単価
		apstrSQL = apstrSQL & "sum(数量) as 数量, "
		apstrSQL = apstrSQL & "sum(金額) as 金額, "
		apstrSQL = apstrSQL & "sum(目標販売数) as 目標販売数, "
		
		apstrSQL = apstrSQL & "期間客数 as 期間客数, "
		apstrSQL = apstrSQL & "期間総売上 as 期間総売上 "

		'◆FROM/WHERE
		'【SVA_ｷｬﾝﾍﾟｰﾝ商品集計表】
		apstrSQL = apstrSQL & xFrom_Where
		
		apstrSQL = apstrSQL & "AND 店舗CD <> '9999' "

		'◆GROUPBY
		apstrSQL = apstrSQL & xGroupBy
		
		apstrSQL = apstrSQL & ",店舗CD "
		apstrSQL = apstrSQL & ",店舗名称 "
		apstrSQL = apstrSQL & ",期間客数 "
		apstrSQL = apstrSQL & ",期間総売上 "

		apstrSQL = apstrSQL & ") WK_ｷｬﾝﾍﾟｰﾝ商品集計表  "
		
		apstrSQL = apstrSQL & xGroupBy

		if cfExecSql(apstrSQL) = false then 
		    Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
		    Call asErrorHTML(SQL_NG)
		    Exit Function
		End If


	else
	'メニュー計
	
		'■キャンペーン合計行を追加
		'◆INSERT
		apstrSQL = xInsertItem
		
		'◆SELECT
		apstrSQL = apstrSQL & xSetectItem

        apstrSQL = apstrSQL & "店舗CD, "    '店舗CD
        apstrSQL = apstrSQL & "店舗名称, "
        apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "  'ﾒﾆｭｰCD
        apstrSQL = apstrSQL & "ﾒﾆｭｰ名称, "        'ﾒﾆｭｰ名称
		 
		apstrSQL = apstrSQL & xSetectItem_sum

        apstrSQL = apstrSQL & "sum(客数), "
        apstrSQL = apstrSQL & "sum(期間総売上), "

        '構成比
        apstrSQL = apstrSQL & "case when sum(期間総売上) = 0 then 0 "
        apstrSQL = apstrSQL & "else round((sum(金額) / sum(期間総売上) * 100),1) end  "
		
		apstrSQL = apstrSQL & " FROM ( "
		
		'SELECT
        apstrSQL = apstrSQL & xSetectItem
   
		apstrSQL = apstrSQL & "9999 as 店舗CD, "
		apstrSQL = apstrSQL & "'' as 店舗名称, "'店舗名称
        apstrSQL = apstrSQL & "'ZZZZZZZZZZZZZZZZZZZZ' as ﾒﾆｭｰCD, "  'ﾒﾆｭｰCD
        apstrSQL = apstrSQL & "'' as ﾒﾆｭｰ名称, "        'ﾒﾆｭｰ名称
   
		apstrSQL = apstrSQL & "0 as 単価, "	
		
		apstrSQL = apstrSQL & "sum(数量) 数量, "
		apstrSQL = apstrSQL & "sum(金額) 金額, "
		apstrSQL = apstrSQL & "sum(目標販売数) 目標販売数, "
		
		'達成率
		apstrSQL = apstrSQL & "0 as 達成率, "
		
		apstrSQL = apstrSQL & "客数, "
		apstrSQL = apstrSQL & "期間総売上, "

		'構成比
		apstrSQL = apstrSQL & "0 as 構成比 "
	
		apstrSQL = apstrSQL & "FROM ( "	
		
		
		'メニュー計集計SQL
		apstrSQL = apstrSQL & xSql_wk
		
 		apstrSQL = apstrSQL & " ) as WK_ﾒﾆｭｰ "
 		
 		'GroupBy
        apstrSQL = apstrSQL & xGroupBy

        apstrSQL = apstrSQL & ",店舗CD "
        apstrSQL = apstrSQL & ",店舗名称 "
        apstrSQL = apstrSQL & ",客数 "
        apstrSQL = apstrSQL & ",期間総売上 "
		
		
		apstrSQL = apstrSQL & " ) as WK_合計 "
		
		'◆GROUPBY
		apstrSQL = apstrSQL & xGroupBy
		
		apstrSQL = apstrSQL & ",店舗CD "
		apstrSQL = apstrSQL & ",店舗名称 "
        apstrSQL = apstrSQL & ",ﾒﾆｭｰCD "
		apstrSQL = apstrSQL & ",ﾒﾆｭｰ名称 "
		

		if cfExecSql(apstrSQL) = false then 
		    Call csOutputLogTxt(Err.Number, "afMakeWk(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", Session("PROCID"))
		    Call asErrorHTML(SQL_NG)
		    Exit Function
		End If	
	
	end if
	

    afMakeWk = True
    
end function
%>

<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Function afCreateSQL() 
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
Dim xCnt

    '----------------------------------------------
    '　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
    '----------------------------------------------
    If CInt(apintDispMode) = 1 Then
        apstrSQL = ""
        apstrSQL = apstrSQL & "SELECT "
		apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
		apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝ名称, "
		apstrSQL = apstrSQL & "集計期間, "
		apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝ期間, "
		apstrSQL = apstrSQL & "店舗CD,"
        apstrSQL = apstrSQL & "店舗名称,"

		apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "
		apstrSQL = apstrSQL & "ﾒﾆｭｰ名称, "
        
		apstrSQL = apstrSQL & "単価, "
		apstrSQL = apstrSQL & "数量, "
		apstrSQL = apstrSQL & "金額, "
		apstrSQL = apstrSQL & "目標販売数, "
		apstrSQL = apstrSQL & "達成率, "
		apstrSQL = apstrSQL & "期間客数, "
		apstrSQL = apstrSQL & "期間総売上, "
		apstrSQL = apstrSQL & "構成比 "
        
    Else
        apstrSQL = "SELECT * "
 
 		'出力パターン
		if (apintPattern = "0") then
		'店舗/メニュー
			apstrSQL = apstrSQL & ", case when 店舗CD = 9999 then '' else "
			apstrSQL = apstrSQL & " '(' + CONVERT(varchar,店舗CD) + ')' +  店舗名称 end 表示店舗名 "
		
		elseif (apintPattern = "1") then
		'メニュー/店舗
			apstrSQL = apstrSQL & ", case when ﾒﾆｭｰCD = 'ZZZZZZZZZZZZZZZZZZZZ' then '' else "
			apstrSQL = apstrSQL & " '(' + ﾒﾆｭｰCD + ')' +  ISNULL(ﾒﾆｭｰ名称,'') end 表示ﾒﾆｭｰ名 "
		
		end if       
        
    End If


    '********  改ページ処理'
    apstrSQL = apstrSQL & " FROM SVA_ｷｬﾝﾍﾟｰﾝ商品集計表 "
    apstrSQL = apstrSQL & "WHERE SESSIONID = '" & apstrSessionID & "' "
    apstrSQL = apstrSQL & "AND 作成日時 = '" & apstrSysDate & "' "

    
 	apstrSQL = apstrSQL & " ORDER BY "
	apstrSQL = apstrSQL & "       CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END"
	
	'出力パターンによって昇順も違う
	if (apintPattern = "0") then
	'店舗/メニュー
		apstrSQL = apstrSQL & "     , 店舗CD,ﾒﾆｭｰCD"
	elseif (apintPattern = "1") then
	'メニュー/店舗
		apstrSQL = apstrSQL & "     , ﾒﾆｭｰCD,店舗CD"
	else
	'メニュー計
		apstrSQL = apstrSQL & "     , ﾒﾆｭｰCD"
	end if
	

    '明細の場合ﾃﾞｰﾀを取得
    If apintDispMode = 1 Then
        Select Case cfMkArraySearchData(apstrSQL, xCnt, apstrMeisaiData, False)
        Case SQL_DATA_NONE
        'データ無し処理
            Call asErrorHTML(SQL_DATA_NONE)
            Exit Function
        Case SQL_NG
        'Dbエラー時処理
            Call asErrorHTML(SQL_NG)
            Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
            Exit Function
        End Select

    Else
        '帳票データの存在チェック
        xResult = csIsReportDataExist(apstrSQL, False)
        Select Case xResult
            Case SQL_NG
                'SQLエラー
                Call asErrorHTML(SQL_NG)
                Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
                Exit Function
            Case SQL_DATA_NONE
                'データ無し
                apintError = SQL_DATA_NONE
                Call asErrorHTML(SQL_DATA_NONE)
                Exit Function
        End Select
    End If

    afCreateSQL = True


End function
%>
<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	Dim xSql
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	
	if (apintPattern = "1") then
	'メニュー/店舗
		xobjSvf.pLayoutFileName = "tar930_2.xml"
	else
	'店舗/メニュー or メニュー計
		xobjSvf.pLayoutFileName = "tar930_1.xml"
	end if
	

	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
			var jOption
			jOption = ''
			jOption = jOption +  'width = 900'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubPdfWin = window.open('../tar930/pop_pdf.asp?hidPdfName=<%=fName%>','',jOption)
			
		//-->
		</script>

<%		
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	afOpenReportHTML = True
	
	
End Function
%>

<%
Sub asMakeKensakuInfoHTML()
'************************************************************************
'*  関数名　　: Sub asMakeKensakuInfoHTML() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************	

Dim xYobi_CF
Dim xYobi_CT
Dim xYobi_SF
Dim xYobi_ST

Dim xCampaignDate
Dim xReqDate


	'個別JavaScript読み込み
	Call asCreateJavascriptForMeisai
		
	
	xYobi_SF = WeekDayName(Weekday(apstrReqDate_F), True)
	xYobi_ST = WeekDayName(Weekday(apstrReqDate_T), True) 
	xYobi_CF = WeekDayName(Weekday(apstrCampaignDate_F), True)
	xYobi_CT = WeekDayName(Weekday(apstrCampaignDate_T), True) 
	
	if (apintDateKikan = "1") then
	'単日
		xReqDate = apstrDispReqDate_F & "(" & xYobi_SF & ")"
	else
	'範囲指定
		xReqDate = apstrDispReqDate_F & "(" & xYobi_SF & ")～" & apstrDispReqDate_T & "(" & xYobi_ST & ")"
	end if

	'キャンペーン名設定
	Dim xCampaignNM
	xCampaignNM = CStr(apstrMeisaiData(P_CON_COL_CAMPAIGNNM, 0))
%>
  
<div id="divMeisai_jouken" style="width:727px;">
<br>

<!-- 検索条件表示部 -->
	<div class="divMeisaiFrame">
	<table class="tbl_link">
	<colgroup>
	    <col width="120px">
	    <col />
	</colgroup>
		<tr>
			<td>キャンペーン名</td>
			<td>：&nbsp;&nbsp;(<%=aplngCampaignCd%>)<%=xCampaignNM%></td>
		</tr>
		<tr>
			<td>キャンペーン期間</td>
			<td>：&nbsp;&nbsp;<%=apstrDispCampaignDate_F%>(<%=xYobi_CF%>)～<%=apstrDispCampaignDate_T%>(<%=xYobi_CT%>)</td>
		</tr>
		<tr>
			<td>集計期間</td>
			<td>：&nbsp;&nbsp;<%=xReqDate%></td>
		</tr>
		  
		</table>
	</div>
	
	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table>
		<tr>
			<!-- データ出力 -->
			<td style="display:block;">
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFTenpo" alt="PDF出力"
				onclick="asjOutPDFOnClick();" />
			</td>	      
		</tr>
	</table>

	<!-- 引継用隠し項目 -->
	<input type="hidden" name="hidWkCreateDate" value="<%=apstrSysDate%>">
<%
end sub
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************

dim xIdx

Dim xGroupNm
Dim xGroupCd_Col
Dim xGroupNm_Col
Dim xGroupKey

Dim xMeisaiNm
Dim xMeisaiCd_Col
Dim xMeisaiNm_Col
Dim xMeisaiKey

Dim wk_GroupCd
Dim xBGColor
Dim xRowIdx
Dim xGroupDispFlg
Dim xTdAlignClass


%>
	<form name="frmMeisai">
<!-- 検索条件部作成 -->
	<% Call asMakeKensakuInfoHTML %>
	
<!-- 明細部 -->
	<br>
	<div id="divMeisaiTable">
	
		<table width="1000px" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<col width="80px" />
			<col width="200px" />
			<col width="70px" />
			<col width="70px" />
			<col width="80px" />
			<col width="70px" />
			<col width="70px" />
			<col width="70px" />
			<col width="100px" />
			<col width="70px" />
		</colgroup>

		<!-- キャンペーン期間と集計期間が違う場合はコメント表示 -->
		<% if (apstrReqDate_F <> apstrCampaignDate_F) or (apstrReqDate_T <> apstrCampaignDate_T) then%>
			<tr>
				<td colspan="10" class="forMessage">※表示の数値は集計期間による値です</td>
			</tr>		
		<% end if %>

		<%	
			if (apintPattern = "1") then
			'メニュー/店舗
				xGroupNm = "メニュー"
				xGroupCd_Col = P_CON_COL_MENUCD
				xGroupNm_Col = P_CON_COL_MENUNM
				xMeisaiNm = "店舗"
				xMeisaiCd_Col = P_CON_COL_TENPOCD
				xMeisaiNm_Col = P_CON_COL_TENPONM
				xGroupKey = "ZZZZZZZZZZZZZZZZZZZZ"
				xMeisaiKey = "9999"
				xTdAlignClass = "cell_right"
				
			else
			'店舗/メニュー
				xGroupNm = "店舗"
				xGroupCd_Col = P_CON_COL_TENPOCD
				xGroupNm_Col = P_CON_COL_TENPONM
				xMeisaiNm = "メニュー"
				xMeisaiCd_Col = P_CON_COL_MENUCD
				xMeisaiNm_Col = P_CON_COL_MENUNM
				xGroupKey = "9999"
				xMeisaiKey = "ZZZZZZZZZZZZZZZZZZZZ"
				xTdAlignClass = "cell_right"
			end if
		%>
		
		<!-- タイトル部 -->
		<tr>
			<td class="cell_header cell_center" nowrap><%=xMeisaiNm%>コード</td>
			<td class="cell_header cell_center" nowrap><%=xMeisaiNm%>名</td>
			<td class="cell_header cell_center" nowrap>単価</td>
			<td class="cell_header cell_center" nowrap>数量</td>
			<td class="cell_header cell_center" nowrap>金額</td>
			<td class="cell_header cell_center" nowrap>目標販売数</td>
			<td class="cell_header cell_center" nowrap>達成率</td>
			<td class="cell_header cell_center" nowrap>期間客数</td>
			<td class="cell_header cell_center" nowrap>期間総売上</td>
			<td class="cell_header cell_center" nowrap>構成比</td>
		</tr>
<% 
	
	
		wk_GroupCd = ""
		
		xGroupDispFlg = true
		
		xRowIdx = 0
		
		for xIdx = 0 to ubound(apstrMeisaiData, 2)

			if (cstr(apstrMeisaiData(xGroupCd_Col, xIdx)) = xGroupKey) and (cstr(apstrMeisaiData(xMeisaiCd_Col, xIdx)) = xMeisaiKey) then 
				xGroupDispFlg = false
			end if		


			'グループタイトル行
			if (apintPattern <> "2") and (xGroupDispFlg) then 
				wk_GroupCd = apstrMeisaiData(xGroupCd_Col, xIdx)
				xRowIdx = 0

			%>
				<!-- 集計グループ名 -->
				<tr>	
					<td class="cell_header cell_left" colspan="10"><%=xGroupNm%>：（<%=apstrMeisaiData(xGroupCd_Col, xIdx)%>）<%=apstrMeisaiData(xGroupNm_Col, xIdx)%></td>
				</tr>
	
			<% end if 
			
			xBGColor = "cell_field_even"	'黄色
		
			if xRowIdx mod 2 = 0 then
				'偶数行は背景色を変更
				xBGColor = "cell_field_odd" '白
			end if
			
			xGroupDispFlg = false
			
			xRowIdx = xRowIdx + 1
			
			%>
			<tr>

			<%if (cstr(apstrMeisaiData(xMeisaiCd_Col, xIdx)) <> xMeisaiKey) then	%>
			
			<!-- 明細行 -->
				<!-- CD -->
				<td class="<%=xBGColor & " " & xTdAlignClass%>"><%=apstrMeisaiData(xMeisaiCd_Col, xIdx)%></td>
				<!-- 名称 -->
				<td class="<%=xBGColor%> cell_left"><%=apstrMeisaiData(xMeisaiNm_Col, xIdx)%></td>
				<!-- 単価 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_TANKA, xIdx))%></td>
				
			
			<% elseif (cstr(apstrMeisaiData(xGroupCd_Col, xIdx)) = xGroupKey) and (cstr(apstrMeisaiData(xMeisaiCd_Col, xIdx)) = xMeisaiKey) then  
				xBGColor = "cell_field"
			%>
				<!-- キャンペーン合計表示 -->
					<td class="cell_header cell_center" colspan="3">キャンペーン&nbsp;合計</td>
			
			<% else 
				xBGColor = "cell_field"
				xGroupDispFlg = true
			%>
				<!-- 集計グループ合計 -->
					<td class="cell_header cell_center" colspan="3"><%=xGroupNm%>&nbsp;計</td>
			
			<% end if %>

				<!-- 数量 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SURYO, xIdx))%></td>
				<!-- 金額 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_KINGAKU, xIdx))%></td>
				<!-- 目標販売数 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_HANBAISU, xIdx))%></td>
				<!-- 達成率 -->
				<td class="<%=xBGColor%> cell_right"><%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_TASSEIRITSU, xIdx),1)%>%</td>
				<!-- 期間客数 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_KYAKUSU, xIdx))%></td>
				<!-- 期間総売上 -->
				<td class="<%=xBGColor%> cell_right"><%=cfChgKingaku(apstrMeisaiData(P_CON_COL_SOURIAGE, xIdx))%></td>
				<!-- 構成比 -->
				<td class="<%=xBGColor%> cell_right"><%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_KOSEIHI, xIdx),1)%>%</td>
			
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
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
Dim xMsg  'エラーメッセージ

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
	case SQL_DATA_DEL
		'「ユーザによりデータが削除されています<br>検索をやり直してください」
		xMsg = MSG_ERR002
	'case 3
		'「勤怠基本マスタが登録されていません」
	'	xMsg = Replace(MSG_INF005,"{0}","勤怠基本")
	case else
	'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select

	if cint(pErr)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if

	'HTML作成
%>
<body>
    <form name="frmMeisai">
<%
	'明細表示時、ワークからの取得データなしの場合は検索部を表示する
	if apHeaderDispFlg = true and pErr = SQL_DATA_NONE then
		Call asMakeKensakuInfoHTML()
	end if %>
	
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>
  </form>

<%	

end sub
%>

