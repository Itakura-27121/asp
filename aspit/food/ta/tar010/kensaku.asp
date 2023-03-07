<!-- kensaku.asp Rev 23.2.28 -->

<%
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 11.6.16
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.16 新規作成 by T.Yamamura
'*  更新履歴　    : 2015/05/29 店舗区分の判断誤りを修正  by 佐藤
'*                : Rev 16.1.27 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*                : Rer 11.6.16 asEditError(vErrCd) を呼び出す際の引数を修正 by 松尾
'*                : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'*                : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 22.7.7  V2A9-301 ios15-ipados15対応　by 村山
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
'◆◆変数宣言◆◆
Dim aplngKigyoCd			'所属企業CD
Dim apstrSelKigyo			'選択企業CD
Dim aplngTenpoCd			'所属店舗CD
Dim apstrAllKigyoCd			'SVR企業CD
Dim apstrUserID				'ﾕｰｻﾞｰID
Dim apstrSessionID			'セッションID
Dim apintScreenId			'呼出元判別用CD(1:tar011 2:tar012 3:tar013)
Dim apstrProgFolder			'起動元ﾌｫﾙﾀﾞ名(tar010 or tar011 or tar012 or tar013)
Dim apstrSystemDateTime		'システム日付(年月日 時分秒)
Dim apintTenpoKbn			'店舗区分（0：店舗 1:本部）
Dim apstrRdoUriage                      '表示条件
Dim apintHizuke				'年月日度指定(1：年 2：月 3：日 )
Dim apintKikan				'日付範囲(0：単日指定 1：範囲指定)
Dim apintMeisaijun			'明細表示順(0：チケット優先 1：クレジット優先)
Dim apintShuturyoku         '出力内容(0：明細のみ 1：総合計のみ 2：明細+総合計)
Dim agstrFromYear			'期間(年FROM)
Dim agstrFromMonth			'期間(月FROM)
Dim agstrFromDay			'期間(日FROM)
Dim agstrToYear				'期間(年TO)
Dim agstrToMonth			'期間(月TO)
Dim agstrToDay				'期間(年TO)
Dim	agstrFromYearM		  	'期間(年FROM)
Dim	agstrToYearM			'期間(年TO)
Dim	agstrFromMonthM			'期間(月FROM)
Dim	agstrToMonthM			'期間(月TO)
Dim	agstrFromYearY			'期間(年FROM)
Dim	agstrToYearY			'期間(年TO)
Dim apstrSeniMotURL			'遷移元URL
Dim agintnextSearchExecuteFlg '検索実行フラグ(画面遷移用)

Dim apstrToday				'当日度
Dim	apstrMonth				'今月度(M_企業ﾏｽﾀ)
Dim apstrShimeStartDate		'月度開始日(M_企業ﾏｽﾀ)
Dim apstrShimeEndDate		'月度終了日(M_企業ﾏｽﾀ)

Dim apstrMasterMonth		'今月度(企業ﾏｽﾀ)
Dim apstrMasterStartDate	'月度開始日(企業ﾏｽﾀ)
Dim apstrMasterEndDate		'月度終了日(企業ﾏｽﾀ)
Dim aglngKigyoCd			'引継企業CD
Dim aglngTenpoCd			'引継店舗CD
Dim agintMeisaiselKigyo		'明細用企業CD
Dim agintMeisaiselTenpo		'明細用店舗CD
Dim hidselTenpo             '引継店舗CD(隠し項目用)
	
Dim agstrSysDate			'システム日付
Dim agstrDefYear			'システム日付-xTemp日(年)
Dim agstrDefMonth			'システム日付-xTemp日(月)
Dim agstrDefDay				'システム日付-xTemp日(日)
	
Dim agstrKessanM			'決算月
Dim agstrKessanD			'決算日
Dim agintNendoFlg			'年度ﾌﾗｸﾞ
Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
Dim agintKbn				'店舗区分【0：店舗 1：本部】
		
Dim agintError				'エラー処理コード

Dim agstrTNendo				'当年度
Dim agstrTGetsudo			'当月度
Dim agstrDateG_F			'対象期間月度FROM
Dim agstrDateG_T			'対象期間月度TO
Dim BACK_URL				'戻り用URL 

%>

<%
Sub asMain_Kensaku()
'************************************************************************
'*  関数名　　: Sub asMain_Kensaku() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rer 11.6.16 新規作成 by T.Yamamura
'*            : Rer 11.6.16 asEditError(vErrCd) を呼び出す際の引数を修正 by 松尾
'************************************************************************

	'値設定
	aplngKigyoCd        = Session("Wk_ComCD")
	aplngTenpoCd        = Session("Wk_BrcCD")
	apstrSessionID      = Session.SessionID
	apstrProgFolder     = LCase(SESSION("PROCID"))
	apstrSystemDateTime = cfSetDatetime()
	apintScreenId       = Right(SESSION("PROCID"),1)
	BACK_URL			= "../" & SESSION("PROCID") & "/default.asp"
	apstrUserID			= Session("LogonId")

	'システム日付を取得(yyyy/mm/dd)
	agstrSysDate = Left(cfSetDatetime(),10)

	'DB接続
	If Not cfConnectDatabase() Then
		Call asEditError(99)
		Exit Sub
	End If

	If Cstr(apintScreenId) = 0 Then
		'店舗区分を取得
		If Not afGetTenpoKbn() Then Exit Sub
	Else
		apintTenpoKbn = "1"
	End If

	'閉店非表示基点日の取得
	If Not afGetMasterBaseDate() Then Exit Sub

	'月度を取得
	If Not afGet_Kessan() Then Exit Sub

	'店舗リスト用ワーク作成
	If Not cfCheckSelectBoxMaster(apintScreenId, aplngKigyoCd, apstrUserID, False) Then
		Call asEditError(SQL_NG)
		Exit Sub	
	End If
	
	'■店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(apintScreenId, aplngKigyoCd, apstrUserID, False) Then
		Exit Sub	
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintScreenId, aplngKigyoCd, apstrUserID, apintTenpoKbn, apstrShimeStartDate, False) Then
		Call asEditError(SQL_NG)
		Exit Sub	
	End If
	    
	'html表示
	If Session("LogonDevice") = G_CON_IPHONE Or Session("LogonDevice") =G_CON_ANDROID_PHONE Then
	    'スマートフォン用 
		Call asMakeHtml_Kensaku_mobile()
	Else
	    'PC用 	    
		Call asMakeHtml_Kensaku()
	End If	
	
	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn()
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rer 11.6.16 新規作成 by T.Yamamura
'*            : Rev 16.1.27 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Dim xSql
Dim xResultCode

	afGetTenpoKbn = False
	
	'店舗マスタからデータ取得
	xSql = ""
	xSql = xSql & " SELECT M_店舗.店舗区分"
	xSql = xSql & " FROM  M_店舗"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND	  M_店舗.店舗CD = " & aplngTenpoCd

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, apintTenpoKbn, "afGetTenpoKbn(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
		Call asEditError(1)
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			Call asEditError(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
        Else
			Call asEditError(G_CON_RESULT_CODE_NG)
        End If
		Exit Function
    End Select
	
	afGetTenpoKbn = True
	
End Function
%>

<%
Function afGetMasterBaseDate()
'************************************************************************
'*  関数名　　: Function afGetMasterBaseDate()
'*  版数　　　: 001
'*  機能概要　: 閉店非表示基点日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: Rer 11.6.16 新規作成 by T.Yamamura
'*            : Rev 16.1.27 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xSysDate
Dim xResultCode

	afGetMasterBaseDate = False

	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aplngKigyoCd

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetMasterBaseDate(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			Call asEditError(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)
        Else
			Call asEditError(G_CON_RESULT_CODE_NG)
        End If
		Exit Function
    End Select

	'システム日付取得(yyyy/mm/dd)
	xSysDate = Left(cfSetDatetime(),10)
    If xCnt > 0 Then
	    Call csGetGetudo(xSysDate,xData(0,0),xData(1,0),apstrMasterMonth)	'月度取得
	    Call csGetGetudoDate(apstrMasterMonth,xData(0,0),xData(1,0),apstrMasterStartDate,apstrMasterEndDate) '月度開始日取得
    End If
	afGetMasterBaseDate = True

End Function
%>
<%
function afGet_Kessan()
'************************************************************************
'*  関数名　　: function afGet_Kessan() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: Rer 11.6.16 新規作成 by T.Yamamura
'*  更新履歴　: 2015/05/29 店舗区分の判断誤りを修正  by 佐藤
'*            : Rev 16.1.27 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'************************************************************************
	Dim aplngTotalData				'検索データ総数
	Dim apstrTblData()				'検索結果データ
	Dim xTemp	
	Dim xCol
	Dim xSql
    Dim xResultCode
	
	afGet_Kessan = False

	'M_企業より決算月・決算日を取得
	'SQL文
	xSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付"
	xSql = xSql & " From M_企業 LEFT JOIN M_企業修正 "
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD "
	xSql = xSql & " Where M_企業.企業CD=" & aplngKigyoCd & "" 
	
	
	'検索データの取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, aplngTotalData, apstrTblData, "afGet_Kessan(kensaku.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	'データ無し処理
		'ﾃﾞｰﾀ無し
			If Cstr(apintScreenId) = "0" Then
			'通常時はｴﾗｰ処理
				Call asEditError(2)
				Exit Function
			Else
			'ｼﾞｰ・ｻﾞｰ・SVR時は企業ﾏｽﾀの日付を設定
				apstrMonth          = apstrMasterMonth
				apstrShimeStartDate = apstrMasterStartDate
				apstrShimeEndDate   = apstrMasterEndDate
			End If		
		exit function
    Case Else
        'SQL_NG
		Call asEditError(1)
		Exit Function
    End Select

	'決算日を求める	
	agstrKessanM = right("00" & apstrTblData(0,0),2)	'決算月
	agstrKessanD = right("00" & apstrTblData(1,0),2)	'決算日
	agintNendoFlg = CLng(apstrTblData(2,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = CLng(apstrTblData(3,0))	'月度ﾌﾗｸﾞ
		
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrTGetsudo)
	'年度を検索
	agstrTNendo = cfGetTaisyoNendo(agstrTGetsudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'初期表示日付を算出
	if apintTenpoKbn = "1" then
		xCol = 4
	else
		xCol = 5
	end if
	
	if apstrTblData(xCol,0)="" or isNull(apstrTblData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrTblData(xCol,0)
	end if
	agstrDefDay = Format(DateAdd("d",-1*CLng(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)
	'初期表示年度を検索
	agstrDefYear = cfGetTaisyoNendo(agstrDefMonth,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	Call csGetGetudoDate(agstrDefMonth, agstrKessanD, agintGetudoFlg, agstrDateG_F, agstrDateG_T)

	afGet_Kessan = true
	
end function
%>
<%
Sub asMakeHtml_Kensaku()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Kensaku()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rer 11.6.16 新規作成 by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'************************************************************************
	Dim xIdx		'カウンタ
	Dim xStartY		'月度開始日(年)
    Dim xStartM		'月度開始日(月)
    Dim	xStartD		'月度開始日(日)
    Dim xKigyoTitle	'企業名ﾀｲﾄﾙ
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xRowSpan
	Dim xWidth1
	Dim xWidth2
	Dim xKensaku    '検索条件取得用(配列)
	Dim xDispCount  '画面遷移回数用
	Dim xCokkieCount'Cookie特定用
	Dim xKensakuOn  '検索実行判定
	Dim xBackurl    '戻り先URL
	Dim xBackFlg    '戻り判定ﾌﾗｸﾞ
    Dim apintIdx
	Dim agintPageCount
	Dim agstrBackUrl '戻り先URL
	Dim apStrSeniMotoURL '戻り先URL(確定)
	Dim xReset
    Dim apstrReducedtaxrateItemOutput

	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if

	'検索実行フラグ取得
	if request("hidKensakuOn") <> "" then
	    xKensakuOn = request("hidKensakuOn")
	else
	    xKensakuOn = 0
	end if
					
	'初期値設定
	apintHizuke = "3"
	apintKikan = "2"
	apintMeisaijun = "0"
	apintShuturyoku = "2"
	apstrRdoUriage = "1"
	apstrReducedtaxrateItemOutput = "checked=checked"
	xYear=left(agstrDefDay,4)
	xMonth=mid(agstrDefDay,6,2)
	xDay=right(agstrDefDay,2)
	agstrFromYear		  = left(agstrDefDay,4)		'期間(年FROM)
	agstrToYear			  = left(agstrDefDay,4)		'期間(年TO)
	agstrFromMonth		  = mid(agstrDefDay,6,2)	'期間(月FROM)
	agstrToMonth		  = mid(agstrDefDay,6,2)	'期間(月TO)
	agstrFromDay		  = right(agstrDefDay,2)	'期間(日FROM)
	agstrToDay			  = right(agstrDefDay,2)	'期間(年TO)
	agstrFromYearM		  = left(agstrDefMonth,4)	'期間(年FROM)
	agstrToYearM		  = left(agstrDefMonth,4)	'期間(年TO)
	agstrFromMonthM		  = mid(agstrDefMonth,6,2)	'期間(月FROM)
	agstrToMonthM		  = mid(agstrDefMonth,6,2)	'期間(月TO)
	agstrFromYearY		  = left(agstrDefYear,4)	'期間(年FROM)
	agstrToYearY		  = left(agstrDefYear,4)	'期間(年TO)

	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If

 	Call cfMoveCount(xCokkieCount, xDispCount)

    If request("hidDispCount") <> "" Then
		'cookieより値取得
		Call cfGetCookieDdown(xBackFlg,xCokkieCount,xDispCount,xKensaku)
		'取得値を変数に設定
		If xKensaku("rdoDateJyoken") <> "" then 
			apintHizuke           = xKensaku("rdoDateJyoken")
		Else
			apintHizuke			  = "3"
		End If
		If xKensaku("rdoDateKikan") <> "" then 
			apintKikan           =  xKensaku("rdoDateKikan")
		Else
			apintKikan			  = "2"
		End If
		If xKensaku("rdoMeisaijun") <> "" then 
			apintMeisaijun           = xKensaku("rdoMeisaijun")
		Else
			apintMeisaijun			  = "0"
		End If
		If xKensaku("rdoShuturyoku") <> "" then 
			apintShuturyoku           = xKensaku("rdoShuturyoku")
		Else
			apintShuturyoku			  = "2"
		End If
		If xKensaku("nextSearchExecuteFlg") <> "" then 
			agintnextSearchExecuteFlg = xKensaku("nextSearchExecuteFlg")
		Else
			agintnextSearchExecuteFlg = "0"
		End If
		'売上金額
		if xKensaku("rdoUriage") <> "" then
			apstrRdoUriage  = xKensaku("rdoUriage") 
		else 
			apstrRdoUriage  = "1" 
		end if

		apstrMasterStartDate  = xKensaku("hidMasterStartDate")	
		apstrSelKigyo         = xKensaku("KigyoCd")	
		aglngTenpoCd          = xKensaku("TenpoCd")
		'apstrMonth            = xKensaku("hidMonth")
		agintMeisaiselKigyo	  = xKensaku("MeisaiselKigyo")	'明細店舗CD
		agintMeisaiselTenpo	  = xKensaku("MeisaiselTenpo")	'明細店舗CD
		agstrFromYear		  = xKensaku("selFromYear")		'期間(年FROM)
		agstrToYear			  = xKensaku("selToYear")		'期間(年TO)
		If xKensaku("selFromMonth") <> "" Then
			agstrFromMonth		  = xKensaku("selFromMonth")	'期間(月FROM)
		End If 
		If xKensaku("selToMonth") <> "" Then
			agstrToMonth		  = xKensaku("selToMonth")		'期間(月TO)
		End If 
		If xKensaku("selFromDay") <> "" Then
			agstrFromDay		  = xKensaku("selFromDay")		'期間(日FROM)
		End If 
		If xKensaku("selToDay") <> "" Then
			agstrToDay			  = xKensaku("selToDay")		'期間(年TO)
		End If 
		If xKensaku("selFromYear") <> "" Then
			agstrFromYearM		  = xKensaku("selFromYear")		'期間(年FROM)
		End If 
		If xKensaku("selToYear") <> "" Then
			agstrToYearM		  = xKensaku("selToYear")		'期間(年TO)
		End If 
		If xKensaku("selFromMonth") <> "" Then
			agstrFromMonthM		  = xKensaku("selFromMonth")	'期間(月FROM)
		End If 
		If xKensaku("selToMonth") <> "" Then
			agstrToMonthM		  = xKensaku("selToMonth")	'期間(月TO)
		End If 
		If xKensaku("selFromYear") <> "" Then
			agstrFromYearY		  = xKensaku("selFromYear")	'期間(年FROM)
		End If 
		If xKensaku("selToYear") <> "" Then
			agstrToYearY		  = xKensaku("selToYear")	'期間(年TO)
		End If 
		agstrBackUrl		  = xKensaku("hidSeniMot")	'戻り先URL		
		'apstrSeniMotURL	  	  = request("hidSeniMot")		'遷移元URL
		
        If xKensaku("reducedtaxrateItemOutput") = "" Or xKensaku("reducedtaxrateItemOutput") = 0 Then   '軽減税率表示
			apstrReducedtaxrateItemOutput  = ""
		End If 
	End If

	Call csSetBackURL("",xBackFlg,agstrBackUrl,BACK_URL,apStrSeniMotoURL)

	If Cstr(Session("Wk_ComType")) = CON_TENPO Then
		xWidth1 = "150px"
		xWidth2 = "650px"
	Else
		xWidth1 = "150px"
		xWidth2 = "250px"
	End If	

%>

<%'HTML本文開始%>
<div id="idMainWrapper"  style="display:none;">

<form method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false" target="_self">

<%'検索条件ヘッダ%>
<table width="100%">
<tr><td>

	<%'検索条件%>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="common_search_cell_header" width="<%=xWidth1%>" rowspan="4">対象期間</td>
		<td class="cell_field" width="<%=xWidth2%>">
			<%Call csDateJyokenHtml(apintHizuke)%>
		</td>
<%'ｼﾞｰ・ｻﾞｰ
   if apstrSelKigyo = "" then
	   '空の場合、"0"(選択なし)を設定する
	   apstrSelKigyo = "0"
   end if
   If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then
%>
		<td width="150px" class="common_search_cell_header"><%=xKigyoTitle%></td>
		<td nowrap colspan="3" class="cell_field" width="250px">
			      <select id="idKigyoSelector" name="selKigyoList" class="sel_100per" style="display:none;"></select>
			      <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
		</td>
	<%ElseIf Cstr(apintScreenId) = "3" Then%>
	<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
	<%call asMakeHtml_tenpo%>
	<%Else%>
	<%call asMakeHtml_tenpo
		apstrSelKigyo = aplngKigyoCd
	%>
	<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngKigyoCd%>" />
	<%End If%>
        </tr>
	<tr>
		<td class="cell_field">
		    <% Call csDateKikanHtml(apintKikan) %>
		</td>
            <%'ｼﾞｰ・ｻﾞｰ
		      If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then		      
		          call asMakeHtml_tenpo
		      end if  
		    %>
	</tr>
	<tr>
		<td class="cell_field">
			<%Call csDateFromHtml(agstrFromYearY,agstrFromYearM,agstrFromMonthM,agstrFromYear, agstrFromMonth, agstrFromDay, CLng(Left(agstrSysDate,4)), CLng(Left(agstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象From")%>
			<input type="hidden" id="idTaCommon_MaxYear_Nendo_From"   value="<% = agstrFromYearY %>">
			<input type="hidden" id="idTaCommon_MinYear_Nendo_From"   value="<% = CLng(agstrFromYearY)-URIAGE_YEARRANGE_PREV%>">
			<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_From" value="<% = agstrFromYearM %>">
			<input type="hidden" id="idTaCommon_MinYear_Gatsudo_From" value="<% = CLng(agstrFromYearM)-URIAGE_YEARRANGE_PREV%>">
			<input type="hidden" id="idTaCommon_MaxYear_Day_From" value="<% = agstrFromYear %>">
			<input type="hidden" id="idTaCommon_MinYear_Day_From" value="<% = CLng(agstrFromYear)-URIAGE_YEARRANGE_PREV%>">
		</td>
	</tr>
	<tr>
		<td class="cell_field">
			<%Call csDateToHtml(agstrToYearY,agstrToYearM,agstrToMonthM,agstrToYear, agstrToMonth, agstrToDay, CLng(Left(agstrSysDate,4)), CLng(Left(agstrSysDate,4)) - URIAGE_YEARRANGE_PREV, 10, 100, "対象To")%>
			<input type="hidden" id="idTaCommon_MaxYear_Nendo_To"   value="<% = agstrToYearY %>">
			<input type="hidden" id="idTaCommon_MinYear_Nendo_To"   value="<% = CLng(agstrToYearY)-URIAGE_YEARRANGE_PREV%>">
			<input type="hidden" id="idTaCommon_MaxYear_Gatsudo_To" value="<% = agstrToYearM %>">
			<input type="hidden" id="idTaCommon_MinYear_Gatsudo_To" value="<% = CLng(agstrToYearM)-URIAGE_YEARRANGE_PREV%>">
			<input type="hidden" id="idTaCommon_MaxYear_Day_To" value="<% = agstrToYear %>">
			<input type="hidden" id="idTaCommon_MinYear_Day_To" value="<% = CLng(agstrToYear)-URIAGE_YEARRANGE_PREV%>">
		</td>
	</tr>
	<tr height="22px">
			<td class="common_search_cell_header">表示条件</td>
        	<td class="sub_cell_field">
				<input type="radio" value="1" name="rdoUriage" id="rdoUriage_1"  <%= cfCompareToChecked(apstrRdoUriage, "1")%>>
				  <label for="rdoUriage_1">純売上（税込）</label>
				<input type="radio" value="2" name="rdoUriage" id="rdoUriage_2"  <%= cfCompareToChecked(apstrRdoUriage, "2")%>>
				  <label for="rdoUriage_2">純売上（税抜）</label>
<%
'本部
  If (apintTenpoKbn = "1") Then
%>
				<br>
<%End If%>
				<input type="radio" value="3" name="rdoUriage" id="rdoUriage_3"  <%= cfCompareToChecked(apstrRdoUriage, "3")%>>
				  <label for="rdoUriage_3">総売上（税込）</label>
				<input type="radio" value="4" name="rdoUriage" id="rdoUriage_4"  <%= cfCompareToChecked(apstrRdoUriage, "4")%>>
				  <label for="rdoUriage_4">総売上（税抜）</label>
        	</td>
	</tr>
	<tr height="22px">
		<td nowrap class="common_search_cell_header">支払明細出力順</td>
		<td nowrap class="cell_field">
			<input type="radio" value="0" name="rdoMeisaijun" id="rdoMeisaijun_0" <%= cfCompareToChecked(Cstr(apintMeisaijun), "0")%>>
				<label for="rdoMeisaijun_0">チケット優先</label>
			<input type="radio" value="1" name="rdoMeisaijun" id="rdoMeisaijun_1" <%= cfCompareToChecked(Cstr(apintMeisaijun), "1")%>>
				<label for="rdoMeisaijun_1">クレジット優先</label>
		</td>
	</tr>
	
<% If Cstr(Session("Wk_ComType")) <> CON_TENPO Then %>
    <tr height="22px">
		<td nowrap class="common_search_cell_header">出力内容</td>
		<td nowrap class="cell_field">
			<input type="radio" value="0" name="rdoShuturyoku" id="rdoShuturyoku_0" <%= cfCompareToChecked(Cstr(apintShuturyoku), "0")%>>
				<label for="rdoShuturyoku_0">店舗明細</label>
			<input type="radio" value="1" name="rdoShuturyoku" id="rdoShuturyoku_1" <%= cfCompareToChecked(Cstr(apintShuturyoku), "1")%>>
				<label for="rdoShuturyoku_1">総合計</label>
			<input type="radio" value="2" name="rdoShuturyoku" id="rdoShuturyoku_2" <%= cfCompareToChecked(Cstr(apintShuturyoku), "2")%>>
				<label for="rdoShuturyoku_2">店舗明細＋総合計</label>
		</td>
    </tr>
<% Else %>
			<input type="hidden" name="rdoShuturyoku" value="0" id="rdoShuturyoku_1">
<% End If %>
	
	<tr height="22px">
		<td nowrap class="common_search_cell_header">軽減税率表示</td>
		<td nowrap class="cell_field">
			<label for="reducedtaxrateItemOutput">
                <input type="checkbox" id="reducedtaxrateItemOutput" name="reducedtaxrateItemOutput" <% = apstrReducedtaxrateItemOutput %> />
				軽減税率の項目を表示する
			</label>
		</td>
	</tr>
       
	</table>

</td></tr>

<%
	If Cstr(request("hidBackflg")) = "1" Then
		xReset = "frmKensaku.reset()"
	Else
		xReset = "frmKensaku.reset();asjSetValue();"
	End If
%>
<!-- リセットボタン -->
<tr><td>

	<table align="right">
	<tr><td>
		<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" align="right" style="cursor:pointer;" alt="入力リセット"
		 onclick="<%=xReset%>;$('*[name=rdoDateJyoken]:checked').trigger('click');">
	</td></tr>
	</table>

</td></tr>
</table>    

	<input type="hidden" name="hidRdoUriage" value="<%=apstrRdoUriage%>">
	<input type="hidden" name="hidrdoHizuke"  value="<%=apintHizuke%>">
	<input type="hidden" name="hidrdoKikan"   value="<%=apintKikan%>">
	<input type="hidden" name="hidMeisaijun"  value="<%=apintMeisaijun%>">
	<input type="hidden" name="hidShuturyoku" value="<%=apintShuturyoku%>">
	<input type="hidden" name="hidMasterStartDate" value="<%=apstrMasterStartDate%>">
	<input type="hidden" name="hidKigyoCd"	value="<%=apstrSelKigyo%>">
	<input type="hidden" name="hidTenpoCd"	value="<%=aglngTenpoCd%>">
	<input type="hidden" name="hidSessionId"value="<%=apstrSessionID%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidMonth"	value="<%=apstrMonth%>">
	<input type="hidden" name="hidFromYear"	value="<%=agstrFromYear%>">
	<input type="hidden" name="hidToYear"	value="<%=agstrToYear%>">
	<input type="hidden" name="hidFromMonth"value="<%=agstrFromMonth%>">
	<input type="hidden" name="hidToMonth"	value="<%=agstrToMonth%>">
	<input type="hidden" name="hidFromDay"	value="<%=agstrFromDay%>">
	<input type="hidden" name="hidToDay"    value="<%=agstrToDay%>">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
	<input type="hidden" name="hidPageCount"value="">
	<input type="hidden" name="hidNow"value="">
	<input type="hidden" name="hidMeisaiselTenpo"value="<%=agintMeisaiselTenpo%>">
	<input type="hidden" name="hidMeisaiselKigyo"value="<%=agintMeisaiselKigyo%>">
	<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
	<input type="hidden" name="hidSysMonth" value="<% = right("00" & DatePart("m",now),2) %>">
	<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
	<input type="hidden" name="hidHeader" >	
	<input type="hidden" name="hidselTenpo" id="idSelect_Tenpo_InitValue" value="<%= aglngTenpoCd %>">
	<input type="hidden" name="Select_Common_TenpoKubun"　 id="idSelect_Common_TenpoKubun"   value="0">
    <input type="hidden" name="Select_Common_FormId" id="idSelect_Common_FormId"  value="idFrmKensaku">	
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintScreenId%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("Wk_ComCD")%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LOGONID")%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrMasterStartDate%>">
    <input type="hidden" id="idSelect_Tenpo_NoSelectLabelType"    value="<%= G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO%>">
    <input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"    value="<%= G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO%>">
	<input type="hidden" name="hidmobileflg" value="0">	
	<input type="hidden" name="hidBunsekiKingaku"  value="">			

<%  'セッションチェック用hidden項目
Call csSessionCheck_hiddenHtml() 
%>	
<%  '画面遷移用hidden項目
Call csMoveDisp_hiddenHtml(xDispCount,xCokkieCount,"",BACK_URL,apStrSeniMotoURL,agintnextSearchExecuteFlg) %>	
</form>
</div>

	<script Language="JavaScript">
	<!--	
	asSetDetail('<%=request("hidKensakuOn")%>');
   if ($("input[name=nextSearchExecuteFlg]").val() != 1){
    $("#idMainWrapper").css("display","");
 	$("#idTenpoSelector").css("display","");
	$("#idKigyoSelector").css("display","");
	asjSetValue();
   }	
	
	//-->	
	</script>
<%
End Sub
%>
<%
Sub asMakeHtml_Kensaku_mobile()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Kensaku_mobile()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rer 11.6.16 新規作成 by T.Yamamura
'*            : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久    
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
	Dim xIdx		'カウンタ
	Dim xStartY		'月度開始日(年)
    Dim xStartM		'月度開始日(月)
    Dim	xStartD		'月度開始日(日)
    Dim xKigyoTitle	'企業名ﾀｲﾄﾙ
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xRowSpan
	Dim xKensaku    '検索条件取得用(配列)
	Dim xBackFlg    '戻り遷移用
	Dim xDispCount  '画面遷移回数用
	Dim xCokkieCount'Cookie特定用
	Dim xKensakuOn  '検索実行判定
	Dim xBackurl    '戻り先URL
    Dim apintIdx
	Dim agintPageCount
	Dim apstrRdoUriage
	Dim xReset
	
	'戻りフラグ取得
	if request("hidBackflg") <> "" then
	    xBackFlg = request("hidBackflg")
	else
	    xBackFlg = 0
	end if
		'検索実行フラグ取得
	if request("hidKensakuOn") <> "" then
	    xKensakuOn = request("hidKensakuOn")
	else
	    xKensakuOn = 0
	end if
		
	'初期値設定
	apintHizuke = "3"
	apintKikan = "2"
	apintMeisaijun = "0"
	apintShuturyoku = "2"
	apstrRdoUriage = "1"
			
	xYear=left(agstrDefDay,4)
	xMonth=mid(agstrDefDay,6,2)
	xDay=right(agstrDefDay,2)
	
	agstrFromYear		  = xYear		'期間(年FROM)
	agstrToYear			  = xYear		'期間(年TO)
	agstrFromMonth		  = xMonth		'期間(月FROM)
	agstrToMonth		  = xMonth		'期間(月TO)
	agstrFromDay		  = xDay		'期間(日FROM)
	agstrToDay			  = xDay		'期間(年TO)
	
	If Cstr(apintScreenId) = "1" Then
		xKigyoTitle = "企業名(R)"
	End If
	If Cstr(apintScreenId) = "2" Then
		xKigyoTitle = "企業名(E)"
	End If

 	Call cfMoveCount(xCokkieCount, xDispCount)

    If request("hidDispCount") <> "" Then
		'cookieより値取得
		Call cfGetCookieDdown(xBackFlg,xCokkieCount,xDispCount,xKensaku)
		'取得値を変数に設定
		apintHizuke           = xKensaku("rdoDateJyoken")	
		apintKikan            = xKensaku("rdoDateKikan")	
		apstrMasterStartDate  = cfNullToDefault(xKensaku("hidMasterStartDate"), apstrMasterStartDate)
		aplngKigyoCd          = cfNullToDefault(xKensaku("hidKigyoCd"), aplngKigyoCd)
		aglngTenpoCd          = xKensaku("TenpoCd")
		apstrSelKigyo         = xKensaku("KigyoCd")	
		agintMeisaiselKigyo	  = xKensaku("MeisaiselKigyo")	'明細店舗CD
		agintMeisaiselTenpo	  = xKensaku("MeisaiselTenpo")	'明細店舗CD
		apstrSessionID        = cfNullToDefault(xKensaku("hidSessionId"), apstrSessionID)
		apstrMonth            = xKensaku("hidMonth")
		apintMeisaijun        = xKensaku("rdoMeisaijun")
		apintShuturyoku       = xKensaku("rdoShuturyoku")
		agstrFromYear		  = xKensaku("selFromYear")		'期間(年FROM)		
		agstrToYear			  = xKensaku("selToYear")		'期間(年TO)
		agstrFromMonth		  = xKensaku("selFromMonth")	'期間(月FROM)
		agstrToMonth		  = xKensaku("selToMonth")		'期間(月TO)
		agstrFromDay		  = xKensaku("selFromDay")		'期間(日FROM)
		agstrToDay			  = xKensaku("selToDay")		'期間(年TO)
		apstrSeniMotURL	  	  = xKensaku("hidSeniMot")		'遷移元URL
		agintnextSearchExecuteFlg	  = xKensaku("nextSearchExecuteFlg")
	End If

	'戻り遷移先URL設定
	if request("hidDispCount") <> "" AND Cstr(xKensakuOn) <> "1" AND Cstr(xBackFlg) <> "1" then
	    apstrSeniMotURL = request("hidBackUrl")
	else if xBackFlg = 1 then
			apstrSeniMotURL = xKensaku("hidSeniMot")
		 else
		    '遷移先がない場合は自画面のURLを設定する
			apstrSeniMotURL = BACK_URL		 
		 end if
	end if
%>

<%'HTML本文開始%>
<div id="idMainWrapper">

<form method="POST" name="frmKensaku" id="idFrmKensaku" onsubmit="return false" target="_self">

<%'検索条件ヘッダ%>
	<%'検索条件%>
	<!--<div class="divKensakuFrame">-->
	<table align="center" class="tbl_radius tbl_border" style="width:100%">
	<!-- 売上日 -->
        <tr>
		<td class="common_search_cell_header">
			<span class = "color-white">売上日</span>
		</td>
		<td class="cell_field">
	<%If Cstr(Session("ComType")) <> CON_ASPIT Then
	  '管理者以外%>
			<select size="1" name="selFromYear" id="idFromYear" class="selNum4" onchange="afGetYoubi();">
		<%For xIdx = agstrFromYear - URIAGE_YEARRANGE_PREV To agstrFromYear%>
			<%If xIdx = CLng(agstrFromYear) Then%>
				<option value='<% = xIdx %>' selected><%=xIdx%></option>
			<%Else%>
				<option value='<% = xIdx %>'><%=xIdx%></option>
			<%End If%>
		<%Next%>	
			</select>
	<%Else
	  '管理者ﾛｸﾞｲﾝ%>
			<input type="text" name="selFromYear" id="idFromYear" maxlength="4" class="txtNum4" onchange="afGetYoubi();" value="<%=agstrTNendo%>">
	<%End If%>
			&nbsp;年&nbsp;

			<select name="selFromMonth" id="idFromMonth" size="1" class="selNum2" onchange="afGetYoubi();">
		<%For xIdx = 1 To 12%>
			<%If xIdx = CLng(agstrFromMonth) Then%>
				<option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
			<%Else%>
				<option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
			<%End If%>
		<%Next%>		
			</select>&nbsp;月&nbsp;

			<select name="selFromDay" id="idFromDay" size="1" class="selNum2" onchange="afGetYoubi();">
		<%For xIdx = 1 To 31%>
			<%If xIdx = CLng(agstrFromDay) Then%>
				<option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
			<%Else%>
				<option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
			<%End If%>
		<%Next%>
			</select>&nbsp;日&nbsp;
			<span id='Youbi'></span>&nbsp;&nbsp;
			<img id="idCalender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します"
			 onclick="csSetCalender('idFromYear','idFromMonth','idFromDay','売上日','',afGetYoubi,'<%= agstrTNendo - URIAGE_YEARRANGE_PREV %>','<%= agstrTNendo %>',10,100);">
		</td>
	</tr>
	<tr>
			<td class="common_search_cell_header">表示条件</td>
        	<td class="sub_cell_field">
				<input type="radio" value="1" name="rdoUriage" id="rdoUriage_1"  <%= cfCompareToChecked(apstrRdoUriage, "1")%>>
				  <label for="rdoUriage_1">純売上(税込)</label>
				<input type="radio" value="2" name="rdoUriage" id="rdoUriage_2"  <%= cfCompareToChecked(apstrRdoUriage, "2")%>>
				  <label for="rdoUriage_2">純売上(税抜)</label>
				<br>
				<input type="radio" value="3" name="rdoUriage" id="rdoUriage_3"  <%= cfCompareToChecked(apstrRdoUriage, "3")%>>
				  <label for="rdoUriage_3">総売上(税込)</label>
				<input type="radio" value="4" name="rdoUriage" id="rdoUriage_4"  <%= cfCompareToChecked(apstrRdoUriage, "4")%>>
				  <label for="rdoUriage_4">総売上(税抜)</label>
        	</td>
	</tr>
    <tr>
		<td class="common_search_cell_header">軽減税率表示</td>
		<td class="cell_field">
			<label for="reducedtaxrateItemOutput">
                <input type="checkbox" id="reducedtaxrateItemOutput" name="reducedtaxrateItemOutput" checked="checked" />
				軽減税率の項目を表示する
			</label>
		</td>
	</tr>

	<tr>
<%'ｼﾞｰ・ｻﾞｰ
   if apstrSelKigyo = "" then
	   '空の場合、"0"(選択なし)を設定する
	   apstrSelKigyo = "0"
   end if
  If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then
%>
		<td class="cell_header_search cell_select_header"><%=xKigyoTitle%></td>
		<td colspan="3" class="cell_field">
			      <select id="idKigyoSelector" name="selKigyoList" style="width:100%;height:80%;"></select>
			      <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=apstrSelKigyo%>">
		</td>
	<%ElseIf Cstr(apintScreenId) = "3" Then%>
	<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
	<%Else%>
	<% 
		apstrSelKigyo = aplngKigyoCd
	%>
	<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngKigyoCd%>" />
	<%End If%>
	</tr>
	<tr>
		<%call asMakeHtml_tenpo_mobile%>
    </tr>
	</table>
<br>
	<!-- リセットボタン -->
	<img src="<%=G_CON_IMG_BTN_SUB_RESET%>" align="right" style="cursor:pointer;" alt="入力リセット"
	 onclick="frmKensaku.reset();afGetYoubi();">
<br>
<br>
<!--</div>-->

	<input type="hidden" name="selToYear">
	<input type="hidden" name="selToMonth">
	<input type="hidden" name="selToDay">
	<input type="hidden" name="hidFromYear"	value="<%=agstrFromYear%>">
	<input type="hidden" name="hidToYear"	value="<%=agstrToYear%>">
	<input type="hidden" name="hidFromMonth"value="<%=agstrFromMonth%>">
	<input type="hidden" name="hidToMonth"	value="<%=agstrToMonth%>">
	<input type="hidden" name="hidFromDay"	value="<%=agstrFromDay%>">
	<input type="hidden" name="hidToDay"    value="<%=agstrToDay%>">
	<input type="hidden" name="hidRdoUriage" value="<%=apstrRdoUriage%>">
	<input type="hidden" name="rdoMeisaijun" value="0">
	<input type="hidden" name="hidShuturyoku" value="0">
	<input type="hidden" name="rdoShuturyoku" value="0">
	<input type="hidden" name="rdoHizuke" value="3">
	<input type="hidden" name="hidrdoHizuke" value="<%=apintHizuke%>">
	<input type="hidden" name="rdoKikan" value="1">
	<input type="hidden" name="hidrdoKikan" value="<%=apintKikan%>">
	<input type="hidden" name="hidMasterStartDate" value="<%=apstrMasterStartDate%>">
	<input type="hidden" name="hidKigyoCd"	value="<%=apstrSelKigyo%>">
	<input type="hidden" name="hidTenpoCd"	value="<%=aglngTenpoCd%>">
	<input type="hidden" name="hidSessionId"value="<%=apstrSessionID%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidMonth"	value="<%=apstrMonth%>">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
	<input type="hidden" name="hidPageCount"value="">
	<input type="hidden" name="hidNow"value="">
	<input type="hidden" name="hidMeisaiselTenpo"value="<%=agintMeisaiselTenpo%>">
	<input type="hidden" name="hidMeisaiselKigyo"value="<%=agintMeisaiselKigyo%>">
	<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
	<input type="hidden" name="hidSysMonth" value="<% = right("00" & DatePart("m",now),2) %>">
	<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
	<input type="hidden" name="hidHeader" >	
	<input type="hidden" name="hidselTenpo" id="idSelect_Tenpo_InitValue" value="<%= aglngTenpoCd %>">
	<input type="hidden" name="hidmobileflg" value="1">
	<input type="hidden" name="hidNextSearchFlg" value="<%= apstrSeniMotURL %>">
	<input type="hidden" name="hidBunsekiKingaku"  value="">			
	<input type="hidden" name="idFcTenpoSelect_TenpoInitialValue" id="idFcTenpoSelect_TenpoInitialValue" value="0">
	<input type="hidden" name="Select_Common_TenpoKubun"　 id="idSelect_Common_TenpoKubun"   value="0">
    <input type="hidden" name="Select_Common_FormId" id="idSelect_Common_FormId"  value="idFrmKensaku">	
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintScreenId%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("Wk_ComCD")%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LOGONID")%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrMasterStartDate%>">
    <input type="hidden" id="idSelect_Tenpo_NoSelectLabelType"    value="<%= G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO%>">
    <input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"    value="<%= G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO%>">
	<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="0">
		
<%  'セッションチェック用hidden項目
Call csSessionCheck_hiddenHtml() %>	
<%  '
Call csMoveDisp_hiddenHtml(xDispCount,xCokkieCount,xKensakuOn,BACK_URL,apstrSeniMotURL,agintnextSearchExecuteFlg) %>	
</form>
</div>
<script language="javascript">
<!--

	//曜日取得
	afGetYoubi();

//-->
</script>

<%
End Sub
%>
<%
Sub asMakeHtml_tenpo()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_tenpo()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev11.6.16 新規作成 by T.Yamamura
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'*            : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'************************************************************************	
    Dim xRowSpan
    Dim xSelSu

    If Cstr(apintScreenId) = "1" Or Cstr(apintScreenId) = "2" Then   
		xRowSpan = "rowspan='7'"
		xSelSu = "12"
	else
		xRowSpan = "rowspan='8'"	
		xSelSu = "14"
	End If

%>
<%'本部
  If (apintTenpoKbn = "1") Then%>
	<td nowrap class="cell_header_search cell_select_header TenpoSearchAreaOpener" width="100px" <%=xRowSpan%>>
		店舗名
		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="22px">  
	</td>
	<td nowrap class="cell_field" width="250px" <%=xRowSpan%>>  
		<select id="idTenpoSelector" name="selTenpo" class="sel_100per" multiple size="<%=xSelSu%>" style="display:none;">
		</select>
	</td>
	<%Else%>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintScreenId, aplngKigyoCd, aplngTenpoCd, Session("LOGONID"), false)%>">
<%End If%>
<%
End Sub
%>
<%
Sub asMakeHtml_tenpo_mobile()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_tenpo_mobile()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rer 11.6.16 新規作成 by T.Yamamura
'************************************************************************	
    Dim xRowSpan
%>
<%'本部
  If (apintTenpoKbn = "1") Then%>
	<td nowrap class="cell_header_search cell_select_header TenpoSearchAreaOpener">  
		店舗名
		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="margin-left:-5px;">
	</td>
	<td class="cell_field">  
		<select id="idTenpoSelector" name="selTenpo" style="width:100%;height:80%;">
		</select>
	</td>
	<%Else%>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintScreenId, aplngKigyoCd, aplngTenpoCd, Session("LOGONID"), false)%>">
<%End If%>
<%
End Sub
%>
