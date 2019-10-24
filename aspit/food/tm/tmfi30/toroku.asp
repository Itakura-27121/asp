<!-- toroku.asp -->
<%
'************************************************************************
'*  ファイル名      : touroku.asp
'*  機能概要        : 登録画面表示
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
Dim objBASP

Dim apstrPgID				'TAR930;通常

Dim apintErrCd				'エラーコード
Dim aplngLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
Dim apstrTenpoCd			'ﾛｸﾞｵﾝ店舗CD
Dim apstrSessionID			'SESSIONID
Dim apstrSysDate			'システム日付

Dim apintPhase				'

'前画面入力値
Dim apstrReqDate_F			'年月日(From)
Dim apstrReqDate_T			'年月日(To)


Dim aplngCampaignCd			'キャンペーンコード
Dim apstrCampaignNm			'キャンペーン名
Dim apintReqMenuTenpoCd
Dim apstrReqTenpoNm


Dim apintReqTenpoCnt
Dim apintArrTenpoCd
Dim apstrArrTenpoNm
Dim apstrArrTenpoChk
Dim arrTenpoCd
Dim arrTenpoNm
Dim arrTenpoChk
Dim arrUpdateCnt


Dim apintReqMenuCnt
Dim apintArrMenuCd
Dim apstrArrMenuNm
Dim apintArrHanbaisu
Dim arrMenuCd
Dim arrMenuNm
Dim arrHanbaisu

'メニュー参照店舗
Dim apstrMenuTenpoData()    '明細表示用取得データ
Dim apstrMenuTenpoCnt		'明細表示用取得データ件数

'店舗データ
Dim apstrTenpoData()        '明細表示用取得データ
Dim apstrTenpoCnt			'明細表示用取得データ件数

'メニューデータ
Dim apstrMenuData()			'明細表示用取得データ
Dim apstrMenuCnt			'明細表示用取得データ件数

'キャンペーン名
Dim apstrCampaignData() 
Dim apintCampaignCnt

Dim apstrErrMsg

Dim apintTenpoKbn			'店舗区分
Dim apstrSvrUserId          'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apstrSql                '明細取得用SQL

Dim apstrTenpoSub_Date
Dim apstrTenpoSub_TepoCd

Dim apHeaderDispFlg         '明細作成時、ヘッダ部分を表示するか否か

Const P_PHASE_SEARCH	= 1		'検索実行
Const P_PHASE_INSERT	= 2		'新規登録
Const P_PHASE_COPY		= 3		'複写登録

Const P_PHASE_SELECT_CAMPAIN = 4'キャンペーン選択時
Const P_PHASE_SELECT_TENPO	= 5	'店舗選択時

Const P_PHASE_UPDATE_INSERT	= 6	'更新(新規登録)
Const P_PHASE_UPDATE_COPY	= 7	'更新(複写登録)
Const P_PHASE_UPDATE_CAMPAIN= 8	'更新(キャンペーン選択時)
Const P_PHASE_UPDATE_TENPO	= 9	'更新(店舗選択時)

Const P_PHASE_DELETE		= 10		'削除
Const P_PHASE_TENPOCHANGE	= 11	'メニュー参照店舗変更時
Const P_PHASE_CAMPAIN_REROAD= 12	'キャンペーン名リロード処理


Const P_CON_COL_MENUCD = 0		'ﾒﾆｭｰCD
Const P_CON_COL_MENUNM = 1		'ﾒﾆｭｰ名称
Const P_CON_COL_HANBAISU = 2	'目標販売数

Const P_CON_COL_TENPOCD = 0		'店舗CD
Const P_CON_COL_TENPONM = 1		'店舗名称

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
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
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

	
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub


	Set objBASP = Server.CreateObject("BASP21")
	
	'----------------------------------------------
	'　セッション/システム値を取得、変数初期化
	'----------------------------------------------
	aplngLogonKigyoCd     = CLng(Trim(CStr(Session("Wk_ComCd"))))
	apstrSessionID        = Session.SessionID
	apstrSvrUserId		  = Session("LogonId")					'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apstrTenpoCd		  = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrPgID			  = SESSION("PROCID")
	apstrSysDate          = cfSetDatetime()
	apintTenpoKbn		  = Cstr(Session("wk_ComType"))
	apstrErrMsg = ""

	'Request値をセット
	call asSetRequest(apintPhase)
	
	select case apintPhase
	'◆登録画面表示◆
	case P_PHASE_INSERT
	'【新規登録】
	
		if not (afGetMenuTenpoData()) then exit sub
		
	case P_PHASE_COPY,P_PHASE_SELECT_CAMPAIN
	'【複写登録 / キャンペーンリンク押下時】
	
		if not (afGetMenuTenpoData()) then exit sub
		if not (afGetMenuData()) then exit sub
		if not (afGetTenpoData()) then exit sub

	
	case P_PHASE_SELECT_TENPO
	'【店舗リンク押下時】
		
		if not (afGetMenuData()) then exit sub
		apstrTenpoCnt = 1
	
	'◆更新処理◆
	case P_PHASE_UPDATE_INSERT,P_PHASE_UPDATE_COPY
	'【更新(新規登録 / 複写登録)】
	
		'重複チェック
		if not (afChekCampaignCd()) then 
			'重複データあり⇒登録画面を再表示
			if not (afGetMenuTenpoData()) then exit sub
		end if

	case P_PHASE_UPDATE_CAMPAIN
	'【更新(キャンペーン選択時)】

	case P_PHASE_UPDATE_TENPO
	'【更新(店舗選択時)】	

		
	case P_PHASE_DELETE
	'【削除】	

	
	case P_PHASE_TENPOCHANGE
	'【メニュー参照店舗変更時】	
	
		if not (afGetMenuData_Change()) then exit sub
		'メニューテーブルだけのHTMLを再作成
		call asMenuChangeHtml()
		exit sub
	
	case P_PHASE_CAMPAIN_REROAD
	'キャンペーン名リロード処理
	
		if not (afGetCampaignNm()) then exit sub
		call asCampaignNmHtml()
		exit sub
	
	end select
	
	'明細HTML作成
	Call asMakeHtml(apintPhase)
	


end sub
%>
<%
Sub asSetRequest(pPhase)
'************************************************************************
'*  関数名　　: Function asSetRequest(pPhase) 
'*  機能概要　: 処理ごとに引数をセットする
'*  引数　　　: pPhase
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

	apintPhase = Cint(Request("phase"))

	select case apintPhase
	'◆登録画面表示◆
	case P_PHASE_INSERT
	'【新規登録】
	
		aplngCampaignCd = Request("CampaignCd")
		apstrReqDate_F = Left(cfSetDatetime(), 10)
		apintReqMenuCnt = 0
		apintReqTenpoCnt = 0

	case P_PHASE_COPY,P_PHASE_SELECT_CAMPAIN,P_PHASE_SELECT_TENPO
	'【複写登録 / キャンペーン選択時 / 店舗選択時】
	
		aplngCampaignCd = Request("CampaignCd")
		apstrCampaignNm = objBASP.Base64(Trim(CStr(Request("CampaignNm"))), 5)
		
		apintReqMenuTenpoCd = Request("TenpoCd")
		apstrReqTenpoNm = objBASP.Base64(Trim(CStr(Request("TenpoNm"))), 5)
		
		apstrReqDate_F = Request("DateF")
		apstrReqDate_T = Request("DateT")
		
	
	'◆更新処理◆
	case P_PHASE_UPDATE_INSERT,P_PHASE_UPDATE_COPY,P_PHASE_UPDATE_CAMPAIN,P_PHASE_UPDATE_TENPO
	'【更新(新規登録 / 複写登録 / キャンペーン選択時 / 店舗選択時)】

		aplngCampaignCd	= Request("CampaignCd")
		apstrCampaignNm = objBASP.Base64(Trim(CStr(Request("CampaignNm"))), 5)

		apintReqMenuTenpoCd	= Request("MenuTenpoCd")
		
		'開始日
        apstrReqDate_F = Request("YearF") & "/" & Request("MonthF") & "/" & Request("DayF")

        '終了日
        apstrReqDate_T = Request("YearT") & "/" & Request("MonthT") & "/" & Request("DayT")

		apintReqTenpoCnt = cint(Request("TenpoCnt"))
		apintArrTenpoCd = Request("TenpoCd")
		apstrArrTenpoNm = objBASP.Base64(Trim(CStr(Request("TenpoNm"))), 5)
		apstrArrTenpoChk = Request("TenpoChk")

		arrTenpoCd = Split(apintArrTenpoCd, ",")
		arrTenpoNm = Split(apstrArrTenpoNm, ",")
		arrTenpoChk = Split(apstrArrTenpoChk, ",")

		apintReqMenuCnt = cint(Request("MenuCnt"))
		apintArrMenuCd = Request("MenuCd")
		apstrArrMenuNm = objBASP.Base64(Trim(CStr(Request("MenuNm"))), 5)
		apintArrHanbaisu = Request("Hanbaisu")

		arrMenuCd = Split(apintArrMenuCd, ",")
		arrMenuNm = Split(apstrArrMenuNm, ",")
		arrHanbaisu = Split(apintArrHanbaisu, ",")
	
	
	case P_PHASE_DELETE
	'【削除】
		
		aplngCampaignCd	= Request("CampaignCd")
	
	case P_PHASE_TENPOCHANGE
	'【メニュー参照店舗変更時】
	
		aplngCampaignCd	= Request("CampaignCd")
		apintReqMenuTenpoCd	= Request("MenuTenpoCd")
		
		'開始日
        apstrReqDate_F = Request("YearF") & "/" & Request("MonthF") & "/" & Request("DayF")
        '終了日
        apstrReqDate_T = Request("YearT") & "/" & Request("MonthT") & "/" & Request("DayT")
		
		apintReqMenuCnt = Request("MenuCnt")
		apintArrMenuCd = Request("MenuCd")
		apintArrHanbaisu = Request("Hanbaisu")


		arrMenuCd = Split(apintArrMenuCd, ",")
		arrHanbaisu = Split(apintArrHanbaisu, ",")
	
	end select

end Sub
%>
<%
Sub asMakeHtml(pPhase)
'************************************************************************
'*  関数名　　: Function asMakeHtml() 
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
%>
	<div id="divTorokuTable">
<%

	select case pPhase
	'◆登録画面表示◆
	case P_PHASE_INSERT
	'新規登録
		Call asMakeTorokuHTML(0)

	case P_PHASE_COPY, P_PHASE_SELECT_CAMPAIN, P_PHASE_SELECT_TENPO
	'複写登録 / キャンペーン選択時 / 店舗選択時
		Call asMakeUpdateHTML()

	
	'◆更新処理◆
	case P_PHASE_UPDATE_INSERT, P_PHASE_UPDATE_COPY
	'更新(新規登録 / 複写登録)	
	
		if (apstrErrMsg = "") then
			'登録処理をする
			call asUpdate(pPhase)
		else
		
			apintPhase = apintPhase - 4
			'メッセージを表示して元の画面を表示する
			Call asMakeTorokuHTML(1)
		end if

		'フェーズを更新前の値に戻す
		
		
	case P_PHASE_UPDATE_CAMPAIN, P_PHASE_UPDATE_TENPO
	'更新(キャンペーン選択時 / 店舗選択時)
		call asUpdate(pPhase)

		
	case P_PHASE_DELETE
	'【削除】
	
		'削除処理をする
		call asDelete()

	end select
	
	%>
	
	
	</div>

<%
end Sub
%>
<%
Function afGetCampaignNm()
'************************************************************************
'*  関数名　　: Function afGetcampaignNm() 
'*  版数　　　: 001
'*  機能概要　: キャンペーン名を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xSql		'SQL文

	afGetcampaignNm = False

	xSql = "SELECT M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD,M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝ名 "
	xSql = xSql & "FROM M_ｷｬﾝﾍﾟｰﾝ設定 "
	
	if (apintTenpoKbn = CON_TENPO) then
		xSql = xSql & "INNER JOIN ( "
		xSql = xSql & " SELECT 企業CD,ｷｬﾝﾍﾟｰﾝCD "
		xSql = xSql & " FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
		xSql = xSql & " WHERE 企業CD = " & aplngLogonKigyoCd 
		xSql = xSql & " AND   店舗CD = " & apstrTenpoCd 
		xSql = xSql & " GROUP BY 企業CD,ｷｬﾝﾍﾟｰﾝCD "
		xSql = xSql & " ) 商品設定TBL "
		
		xSql = xSql & "ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = 商品設定TBL.企業CD "
		xSql = xSql & "AND M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = 商品設定TBL.ｷｬﾝﾍﾟｰﾝCD "
	
	end if
	
	
	xSql = xSql & "WHERE M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = " & aplngLogonKigyoCd 
	xSql = xSql & " Order by M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD "
 
	Select Case cfMkArraySearchData(xSql,apintCampaignCnt,apstrCampaignData,false)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetCampaignNm(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		exit function
	Case SQL_DATA_NONE
	Case SQL_SUCCESS
	End Select

	afGetcampaignNm = True

End Function
%>
<%
Sub asCampaignNmHtml()
'************************************************************************
'*  関数名　　: Sub asCampaignNmHtml() 
'*  機能概要　: キャンペーン名HTML
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
dim xIdx
%>
	<option value="0" selected>選択なし</option>
	<%for xIdx = 0 to apintCampaignCnt -1 %>
	
		<option value="<%=apstrCampaignData(0,xIdx)%>"
			<% If Cstr(Request("CampaignCd")) = Cstr(apstrCampaignData(0,xIdx)) Then Response.Write("selected") End If%>>
			<%=apstrCampaignData(1,xIdx)%>
		</option>
		
		
	<%next%>

<%
end Sub
%>
<%
Function afGetMenuData_Change()
'************************************************************************
'*  関数名　　: Function afGetMenuData_Change() 
'*  機能概要　: メニューデータ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xCnt
Dim xTenpoCD
Dim xTenpoCD_C
Dim xIdx


	afGetMenuData_Change = false
	
    apstrSQL = ""
    apstrSQL = apstrSQL & " SELECT count(企業CD) "
    apstrSQL = apstrSQL & " FROM M_店舗ﾒﾆｭｰ "
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
	apstrSQL = apstrSQL & " AND   店舗CD = " & apintReqMenuTenpoCd
 
	Select Case cfGetSearchData(apstrSQL,xCnt,false)
		Case SQL_NG
			'ｴﾗｰ
			Call asDispHTML(SQL_NG)
			Call csOutputLogTxt(err.number,"afGetMenuData_Change(toroku.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			exit function
		Case SQL_DATA_NONE

		Case SQL_SUCCESS
	End Select
	
    apstrSQL = ""
	

	if (xCnt = "0") then
	'M_ﾒﾆｭｰからﾒﾆｭｰ名称を取得

        apstrSQL = apstrSQL & "SELECT ﾒﾆｭｰCD,"
        apstrSQL = apstrSQL & " CASE WHEN 新予約日 <=  '" & apstrReqDate_F & "' THEN 新ﾒﾆｭｰ名称 "
        apstrSQL = apstrSQL & " ELSE ﾒﾆｭｰ名称 END ﾒﾆｭｰ名称 "
       
        '【M_ﾒﾆｭｰ】
        apstrSQL = apstrSQL & "FROM M_ﾒﾆｭｰ "

        ''【WHERE条件】
        apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
        apstrSQL = apstrSQL & " AND   業態CD = "
		apstrSQL = apstrSQL & " (SELECT 業態CD "
		apstrSQL = apstrSQL & "  FROM M_店舗 WHERE 企業CD = " & aplngLogonKigyoCd
		apstrSQL = apstrSQL & " AND 店舗CD = " & apintReqMenuTenpoCd & ") "
		
        apstrSQL = apstrSQL & " AND ﾒﾆｭｰCD in ( "
  
 		for xIdx = 0 to UBound(arrMenuCd)
			if (xIdx = 0) then
				apstrSQL = apstrSQL & "'" & arrMenuCd(xIdx) & "'"
			else
			    apstrSQL = apstrSQL & ",'" & arrMenuCd(xIdx) & "'"
			end if
		next 
       
         apstrSQL = apstrSQL & " ) "
       
        'apstrSQL = apstrSQL & " AND   予約日 <= '" & apstrReqDate_F & "'"
        'apstrSQL = apstrSQL & " AND   終了日 >  '" & apstrReqDate_T & "'"
        apstrSQL = apstrSQL & " AND NOT (予約日 > '" & apstrReqDate_T & "'"
        apstrSQL = apstrSQL & " OR       終了日 < '" & apstrReqDate_F & "')"
        
        apstrSQL = apstrSQL & " ORDER BY ﾒﾆｭｰCD"
	
	else
	'M_店舗ﾒﾆｭｰからﾒﾆｭｰ名称を取得
	
        apstrSQL = apstrSQL & "SELECT ﾒﾆｭｰCD,"
        apstrSQL = apstrSQL & " CASE WHEN 新予約日 <=  '" & apstrReqDate_F & "' THEN 新ﾒﾆｭｰ名称 "
        apstrSQL = apstrSQL & " ELSE ﾒﾆｭｰ名称 END ﾒﾆｭｰ名称 "
       
        '【M_店舗ﾒﾆｭｰ】
        apstrSQL = apstrSQL & "FROM M_店舗ﾒﾆｭｰ "

        ''【WHERE条件】
        apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
		apstrSQL = apstrSQL & " AND 店舗CD = " & apintReqMenuTenpoCd
        apstrSQL = apstrSQL & " AND ﾒﾆｭｰCD in ( "
  
 		for xIdx = 0 to UBound(arrMenuCd)
			if (xIdx = 0) then
				apstrSQL = apstrSQL & "'" & arrMenuCd(xIdx) & "'"
			else
			    apstrSQL = apstrSQL & ",'" & arrMenuCd(xIdx) & "'"
			end if
		next 
       
         apstrSQL = apstrSQL & " ) "
        
        'apstrSQL = apstrSQL & " AND 予約日 <= '" & apstrReqDate_F & "'"
        'apstrSQL = apstrSQL & " AND 終了日 >  '" & apstrReqDate_T & "'"
        apstrSQL = apstrSQL & " AND NOT (予約日 > '" & apstrReqDate_T & "'"
        apstrSQL = apstrSQL & " OR       終了日 < '" & apstrReqDate_F & "')"
        
        apstrSQL = apstrSQL & " ORDER BY ﾒﾆｭｰCD"
	
	end if

    '明細の場合ﾃﾞｰﾀを取得
    Select Case cfMkArraySearchData(apstrSQL, apstrMenuCnt, apstrMenuData, false)
    Case SQL_DATA_NONE
    'データ無し処理

    Case SQL_NG
    'Dbエラー時処理
        Call asDispHTML(SQL_NG)
		Call csOutputLogTxt(err.number,"afGetMenuData_Change(toroku.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
        Exit Function
    End Select	
	
	afGetMenuData_Change = true
%>

<%
end Function
%>
<%
Sub asMenuChangeHtml()
'************************************************************************
'*  関数名　　: Function asMenuChangeHtml() 
'*  機能概要　: メニュー参照店舗変更時HTML
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
dim xIdx
dim xIdx_m
dim xMenuNm


%>
	<div id="divMenuTable">
	
		<table id="idTblMenu" width="490px">
		<colgroup>
			<col width="100px" />
			<col width="240px" />
			<col width="90px" />
			<col width="60px" />
		</colgroup>
					
			<tr>
				<td class="cell_header cell_center">メニューCD</td>
				<td class="cell_header cell_center">メニュー名</td>
				<td class="cell_header cell_center">目標販売数</td>
				<td class="cell_header cell_center">選択</td>
			</tr>
						
			<%for xIdx = 0 to apintReqMenuCnt -1 
				xMenuNm = ""
			%>
				
				<tr>
					<!-- ﾒﾆｭｰCD -->
					<td class="cell_field cell_right">
						<label id="lblMenuCd<% = xIdx %>"><%=arrMenuCd(xIdx)%></label>
					</td>
					<!-- ﾒﾆｭｰ名 -->
					<td class="cell_field">
					
					<%for xIdx_m = 0 to apstrMenuCnt -1 
						if ( arrMenuCd(xIdx)= apstrMenuData(P_CON_COL_MENUCD,xIdx_m)) then
							xMenuNm = apstrMenuData(P_CON_COL_MENUNM,xIdx_m)
							exit for
						end if
					next%>
					
						<label id="lblMenuNm<% = xIdx %>"><%=xMenuNm%></label>
					</td>
					<!-- 目標販売数 -->
					<td class="cell_field cell_center">
						<input type="text" id="idHanbaisu<% = xIdx %>" name="hanbaisu<% = xIdx %>" class="txtNum8" 
						value='<%=arrHanbaisu(xIdx)%>' maxlength="8">
					</td>
					<!-- 解除ボタン -->
					<td class="cell_field cell_center">
						<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" id="imgMenuClear<% = xIdx %>" alt="解除" class="img_right img_button"
						     onclick="afOnclickMenuReleseBtn(this);" />
								
					</td>
				</tr>
					
			<%next%>				

		</table>				
	</div>

<%
end Sub
%>


<%
Function afChekCampaignCd()
'************************************************************************
'*  関数名　　: Function afChekCampaignCd() 
'*  版数　　　: 001
'*  機能概要　: キャンペーンコードの重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xSql		'SQL文
Dim xCampaignCd		

	afChekCampaignCd = False


	'重複コードチェック
	xSql = "SELECT ｷｬﾝﾍﾟｰﾝCD FROM M_ｷｬﾝﾍﾟｰﾝ設定" & _
			   " WHERE 企業CD=" & aplngLogonKigyoCd & " and ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd 
 
	Select Case cfGetSearchData(xSql,xCampaignCd,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afChekCampaignCd(toroku.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
		Case SQL_SUCCESS
			'重複コードあり
			apstrErrMsg = "キャンペーンCD「" & aplngCampaignCd & "」は登録済みです。"
			exit function
	End Select

	afChekCampaignCd = True

End Function
%>

<%
Function afGetMenuTenpoData()
'************************************************************************
'*  関数名　　: Function afGetMenuTenpoData() 
'*  機能概要　: メニュー参照店舗データ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

	afGetMenuTenpoData = false
	
	
    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
    apstrSQL = ""
    apstrSQL = apstrSQL & "SELECT "
	apstrSQL = apstrSQL & "店舗CD, "
	apstrSQL = apstrSQL & "店舗名称 "

    apstrSQL = apstrSQL & "FROM M_店舗 "
    apstrSQL = apstrSQL & "WHERE 企業CD = " & aplngLogonKigyoCd 
    
 	'店舗マスタのサブクエリ
	apstrSQL = apstrSQL & " AND ( M_店舗.店舗CD in (select 店舗CD from ( "
	apstrSQL = apstrSQL & cfGetSelectedTenpoSubQuery(0, aplngLogonKigyoCd, apstrSvrUserId, 0, apstrReqDate_F, aplngLogonKigyoCd, 0)
	apstrSQL = apstrSQL & " ) WK_選択店舗 ) "
	apstrSQL = apstrSQL & ") "
    
 	apstrSQL = apstrSQL & " ORDER BY 店舗CD"
	

    '明細の場合ﾃﾞｰﾀを取得
    Select Case cfMkArraySearchData(apstrSQL, apstrMenuTenpoCnt, apstrMenuTenpoData, false)
    Case SQL_DATA_NONE
    'データ無し処理
        apstrErrMsg = "メニュー参照店舗のデータがありません。"
    Case SQL_NG
    'Dbエラー時処理
        Call asErrorHTML(SQL_NG)
        Call csOutputLogTxt(Err.Number, "afGetMenuTenpoData(toroku.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
        Exit Function
    End Select	
	
	afGetMenuTenpoData = true
%>

<%
end Function
%>
<%
Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 店舗データ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

	afGetTenpoData = false
	
    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
    apstrSQL = ""
    apstrSQL = apstrSQL & "SELECT "
	apstrSQL = apstrSQL & "M_店舗.店舗CD, "
	apstrSQL = apstrSQL & "M_店舗.店舗名称 "

    apstrSQL = apstrSQL & "FROM M_店舗 "
    
    '【M_ｷｬﾝﾍﾟｰﾝ設定詳細】
    apstrSQL = apstrSQL & "INNER JOIN ( "
    
    apstrSQL = apstrSQL & " select 企業CD,店舗CD "
    apstrSQL = apstrSQL & " from M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
    apstrSQL = apstrSQL & " where 企業CD = " & aplngLogonKigyoCd 
    apstrSQL = apstrSQL & " and   ｷｬﾝﾍﾟｰﾝCD  = " & aplngCampaignCd 
    apstrSQL = apstrSQL & " and   店舗CD <> 0 "
    apstrSQL = apstrSQL & " group by 企業CD,店舗CD "
    
    apstrSQL = apstrSQL & ") ｷｬﾝﾍﾟｰﾝ登録店舗TBL "

    apstrSQL = apstrSQL & "ON  M_店舗.企業CD = ｷｬﾝﾍﾟｰﾝ登録店舗TBL.企業CD "
    apstrSQL = apstrSQL & "AND M_店舗.店舗CD = ｷｬﾝﾍﾟｰﾝ登録店舗TBL.店舗CD "

    apstrSQL = apstrSQL & "WHERE M_店舗.企業CD = " & aplngLogonKigyoCd 
    
 	apstrSQL = apstrSQL & " ORDER BY M_店舗.店舗CD"
	

    '明細の場合ﾃﾞｰﾀを取得
    Select Case cfMkArraySearchData(apstrSQL, apstrTenpoCnt, apstrTenpoData, false)
    Case SQL_DATA_NONE
    'データ無し処理
    Case SQL_NG
    'Dbエラー時処理
        Call asErrorHTML(SQL_NG)
        Call csOutputLogTxt(Err.Number, "afGetTenpoData(toroku.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
        Exit Function
    End Select	
	
	afGetTenpoData = true
%>

<%
end Function
%>


<%
Function afGetMenuData()
'************************************************************************
'*  関数名　　: Function afGetMenuData() 
'*  機能概要　: メニューデータ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xCnt
Dim xTenpoCD
Dim xTenpoCD_C


	afGetMenuData = false

	if (apintPhase = P_PHASE_SELECT_TENPO) then
	'店舗リンク押下時
		xTenpoCD = apintReqMenuTenpoCd
		xTenpoCD_C = apintReqMenuTenpoCd
		
	else
	'キャンペーンリンク押下時/複写登録
		xTenpoCD = apintReqMenuTenpoCd
		xTenpoCD_C = 0
	
	end if
	
	
    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
    apstrSQL = ""
    apstrSQL = apstrSQL & " SELECT count(企業CD) "
    apstrSQL = apstrSQL & " FROM M_店舗ﾒﾆｭｰ "
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
	apstrSQL = apstrSQL & " AND   店舗CD = " & xTenpoCD
 
	Select Case cfGetSearchData(apstrSQL,xCnt,false)
		Case SQL_NG
			'ｴﾗｰ
			Call asDispHTML(SQL_NG)
			Call csOutputLogTxt(err.number,"afGetMenuData(toroku.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPgID)
			exit function
		Case SQL_DATA_NONE

		Case SQL_SUCCESS
	End Select
	
    apstrSQL = ""
	

	if (xCnt = "0") then
	'M_ﾒﾆｭｰからﾒﾆｭｰ名称を取得

        apstrSQL = apstrSQL & "SELECT "
        apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD, "
        apstrSQL = apstrSQL & "ﾒﾆｭｰTBL.ﾒﾆｭｰ名称, "
        apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定詳細.目標販売数 "

        '【M_ｷｬﾝﾍﾟｰﾝ設定詳細】
        apstrSQL = apstrSQL & "FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "

        '【M_ｷｬﾝﾍﾟｰﾝ設定】
        apstrSQL = apstrSQL & "INNER JOIN M_ｷｬﾝﾍﾟｰﾝ設定 "
        apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = M_ｷｬﾝﾍﾟｰﾝ設定.企業CD "
        apstrSQL = apstrSQL & "AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD = M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD "

        '【M_ﾒﾆｭｰ】
        apstrSQL = apstrSQL & "LEFT JOIN ( "
        apstrSQL = apstrSQL & " select 企業CD,ﾒﾆｭｰCD, "
        apstrSQL = apstrSQL & " case when 新予約日 <=  '" & apstrReqDate_F & "' then 新ﾒﾆｭｰ名称 "
        apstrSQL = apstrSQL & " else ﾒﾆｭｰ名称 end ﾒﾆｭｰ名称 "
        apstrSQL = apstrSQL & " from M_ﾒﾆｭｰ "
        apstrSQL = apstrSQL & " where 企業CD = " & aplngLogonKigyoCd
        apstrSQL = apstrSQL & " and   業態CD = "
		apstrSQL = apstrSQL & " (SELECT 業態CD "
		apstrSQL = apstrSQL & "  FROM M_店舗 WHERE 企業CD = " & aplngLogonKigyoCd
		apstrSQL = apstrSQL & " AND 店舗CD = " & xTenpoCD & ")"
        'apstrSQL = apstrSQL & " AND   予約日 <= '" & apstrReqDate_F & "'"
        'apstrSQL = apstrSQL & " AND   終了日 >  '" & apstrReqDate_T & "'"
        apstrSQL = apstrSQL & " AND NOT (予約日 > '" & apstrReqDate_T & "'"
        apstrSQL = apstrSQL & " OR       終了日 < '" & apstrReqDate_F & "')"
        apstrSQL = apstrSQL & " ) ﾒﾆｭｰTBL "

        apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = ﾒﾆｭｰTBL.企業CD "
        apstrSQL = apstrSQL & "AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD = ﾒﾆｭｰTBL.ﾒﾆｭｰCD "

        '【WHERE条件】
        apstrSQL = apstrSQL & " WHERE M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = " & aplngLogonKigyoCd
        apstrSQL = apstrSQL & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd
        apstrSQL = apstrSQL & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = " & xTenpoCD_C
        apstrSQL = apstrSQL & " ORDER BY M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD"
	
	else
	'M_店舗ﾒﾆｭｰからﾒﾆｭｰ名称を取得
	
		apstrSQL = apstrSQL & "SELECT "
		apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD, "
		apstrSQL = apstrSQL & "店舗ﾒﾆｭｰTBL.ﾒﾆｭｰ名称, "
		apstrSQL = apstrSQL & "M_ｷｬﾝﾍﾟｰﾝ設定詳細.目標販売数 "
	
		'【M_ｷｬﾝﾍﾟｰﾝ設定詳細】
		apstrSQL = apstrSQL & "FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "

		'【M_ｷｬﾝﾍﾟｰﾝ設定】
		apstrSQL = apstrSQL & "INNER JOIN M_ｷｬﾝﾍﾟｰﾝ設定 "
 		apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = M_ｷｬﾝﾍﾟｰﾝ設定.企業CD "
		apstrSQL = apstrSQL & "AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD = M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD "
	
		'【M_店舗ﾒﾆｭｰ】
		apstrSQL = apstrSQL & "LEFT JOIN ( "
		apstrSQL = apstrSQL & " select 企業CD,店舗CD,ﾒﾆｭｰCD, "
		apstrSQL = apstrSQL & " case when 新予約日 <=  '" & apstrReqDate_F & "' then 新ﾒﾆｭｰ名称 "
		apstrSQL = apstrSQL & " else ﾒﾆｭｰ名称 end ﾒﾆｭｰ名称 "
		apstrSQL = apstrSQL & " from M_店舗ﾒﾆｭｰ "
		apstrSQL = apstrSQL & " where 企業CD = " & aplngLogonKigyoCd
		apstrSQL = apstrSQL & " and   店舗CD = " & xTenpoCD
		'apstrSQL = apstrSQL & " AND   予約日 <= '" & apstrReqDate_F & "'"
		'apstrSQL = apstrSQL & " AND   終了日 >  '" & apstrReqDate_T & "'"
		apstrSQL = apstrSQL & " AND NOT (予約日 > '" & apstrReqDate_T & "'"
		apstrSQL = apstrSQL & " OR       終了日 < '" & apstrReqDate_F & "')"
		apstrSQL = apstrSQL & " ) 店舗ﾒﾆｭｰTBL "
		
		apstrSQL = apstrSQL & "ON  M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = 店舗ﾒﾆｭｰTBL.企業CD "
		apstrSQL = apstrSQL & "AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD = 店舗ﾒﾆｭｰTBL.ﾒﾆｭｰCD "
		
		if (apintPhase = P_PHASE_SELECT_TENPO) then
			apstrSQL = apstrSQL & "AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = 店舗ﾒﾆｭｰTBL.店舗CD "
		else
			apstrSQL = apstrSQL & "AND M_ｷｬﾝﾍﾟｰﾝ設定.参照店舗CD = 店舗ﾒﾆｭｰTBL.店舗CD "
		end if
    
		'【WHERE条件】
		apstrSQL = apstrSQL & " WHERE M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD = " & aplngLogonKigyoCd
		apstrSQL = apstrSQL & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd
		apstrSQL = apstrSQL & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD =" & xTenpoCD_C
 		apstrSQL = apstrSQL & " ORDER BY M_ｷｬﾝﾍﾟｰﾝ設定詳細.ﾒﾆｭｰCD"
	
	end if



    '明細の場合ﾃﾞｰﾀを取得
    Select Case cfMkArraySearchData(apstrSQL, apstrMenuCnt, apstrMenuData, false)
    Case SQL_DATA_NONE
    'データ無し処理
         Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    Case SQL_NG
    'Dbエラー時処理
        Call asErrorHTML(SQL_NG)
        Call csOutputLogTxt(Err.Number, "afGetMenuData(toroku.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
        Exit Function
    End Select	
	
	afGetMenuData = true
	
end Function
%>

<%
Sub asInsertSql_Rireki()
'************************************************************************
'*  関数名　　: asInsertSql_Rireki() 
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

	
	apstrSQL ="INSERT INTO M_履歴_ｷｬﾝﾍﾟｰﾝ設定 "
	apstrSQL = apstrSQL & "(変更日付, "
	apstrSQL = apstrSQL & "企業CD, "
	apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
	apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝ名, "
	apstrSQL = apstrSQL & "開始日, "
	apstrSQL = apstrSQL & "終了日, "
	apstrSQL = apstrSQL & "参照店舗CD, "
	apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
	apstrSQL = apstrSQL & "更新日付) "
    apstrSQL = apstrSQL & " SELECT "
    apstrSQL = apstrSQL & "'" & cfSetDatetime() & "', "
	apstrSQL = apstrSQL & "企業CD, "
	apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
	apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝ名, "
	apstrSQL = apstrSQL & "開始日, "
	apstrSQL = apstrSQL & "終了日, "
	apstrSQL = apstrSQL & "参照店舗CD, "
	apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
	apstrSQL = apstrSQL & "更新日付 "

    apstrSQL = apstrSQL & "FROM M_ｷｬﾝﾍﾟｰﾝ設定 "
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
    apstrSQL = apstrSQL & " AND ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd


end sub
%>
<%
Sub asInsertSql_RirekiShosai(pTenpoCd)
'************************************************************************
'*  関数名　　: asInsertSql_RirekiShosai() 
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

    apstrSQL = "INSERT INTO M_履歴_ｷｬﾝﾍﾟｰﾝ設定詳細 "
    apstrSQL = apstrSQL & "(変更日付, "
    apstrSQL = apstrSQL & "企業CD, "
    apstrSQL = apstrSQL & "店舗CD, "
    apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
    apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "
    apstrSQL = apstrSQL & "目標販売数, "
    apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
    apstrSQL = apstrSQL & "更新日付) "
    apstrSQL = apstrSQL & " SELECT "
    apstrSQL = apstrSQL & "'" & cfSetDatetime() & "', "
    apstrSQL = apstrSQL & "企業CD, "
    apstrSQL = apstrSQL & "店舗CD, "
    apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
    apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "
    apstrSQL = apstrSQL & "目標販売数, "
    apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
    apstrSQL = apstrSQL & "更新日付 "
    apstrSQL = apstrSQL & "FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
    apstrSQL = apstrSQL & " AND ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd
    
    if (pTenpoCd <> "") then
		apstrSQL = apstrSQL & " AND M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = " & pTenpoCd
    end if

end sub
%>

<%
Sub asDeleteSql_Shosai(pTenpoCd)
'************************************************************************
'*  関数名　　: asDeleteSql_Shosai() 
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

	apstrSQL ="DELETE FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
	apstrSQL = apstrSQL & " AND   ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd
    
    if (pTenpoCd <> "") then
		apstrSQL = apstrSQL & " AND 店舗CD = " & pTenpoCd
    end if

end sub
%>

<%
Function asExeCute(pStrSql, pFunctionNm, pLog)
'************************************************************************
'*  関数名　　: asExeCute() 
'*  機能概要　: SQL作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xRecCont

	asExeCute = false
	
	objConn.EXECUTE pStrSql,xRecCont
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,pStrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Call csOutputLogTxt(Err.Number, pFunctionNm & "(toroku.asp):" & Err.Description & "【SQL】" & pStrSql, "Error",apstrPgID)
		exit function
	else
		if (pLog) then
			CALL csInsLog(1,pStrSql,xRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if	

	asExeCute = true

end function
%>

<%
Sub asDelete()
'************************************************************************
'*  関数名　　: asDelete() 
'*  機能概要　: 削除処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

on error resume next

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	'------------------
	'履歴登録
	'------------------
	'①M_ｷｬﾝﾍﾟｰﾝ設定⇒M_履歴_ｷｬﾝﾍﾟｰﾝ設定（登録）
	Call asInsertSql_Rireki
	
	'SQL実行
	if Not(asExeCute(apstrSQL,"asDelete",false)) then
		call asDispHTML(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		exit sub
	end if
	
		
	'②M_ｷｬﾝﾍﾟｰﾝ設定（削除）
	apstrSQL ="DELETE FROM M_ｷｬﾝﾍﾟｰﾝ設定 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
	apstrSQL = apstrSQL & " AND   ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd
	
	'SQL実行
	if Not(asExeCute(apstrSQL,"asDelete",true)) then
		call asDispHTML(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		exit sub
	end if
		
	
	'③M_ｷｬﾝﾍﾟｰﾝ設定詳細⇒M_履歴_ｷｬﾝﾍﾟｰﾝ設定詳細（登録）
	Call asInsertSql_RirekiShosai("")
	
	'SQL実行
	if Not(asExeCute(apstrSQL,"asDelete",false)) then
		call asDispHTML(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		exit sub
	end if
	
	
	'④M_ｷｬﾝﾍﾟｰﾝ設定詳細（削除）
	Call asDeleteSql_Shosai("")

	'SQL実行
	if Not(asExeCute(apstrSQL,"asDelete",true)) then
		call asDispHTML(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		exit sub
	end if
			
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	
	call asDispHTML(P_PHASE_DELETE)
	
end Sub
%>

<%
Sub asUpdate(pPhase)
'************************************************************************
'*  関数名　　: Function asUpdate() 
'*  機能概要　: 参照店舗データ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xCnt
Dim xRecCnt

dim aplngIdx_t
dim aplngIdx_m
Dim xUpMenuCnt

on error resume next

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	
	if (pPhase = P_PHASE_UPDATE_INSERT)  or (pPhase = P_PHASE_UPDATE_COPY) then
	'------------------
	'新規登録/複写登録
	'------------------
	
		'①M_ｷｬﾝﾍﾟｰﾝ設定・登録
		apstrSQL ="INSERT INTO M_ｷｬﾝﾍﾟｰﾝ設定 "
		apstrSQL = apstrSQL & "(企業CD, "
		apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
		apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝ名, "
		apstrSQL = apstrSQL & "開始日, "
		apstrSQL = apstrSQL & "終了日, "
		apstrSQL = apstrSQL & "参照店舗CD, "
		apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
		apstrSQL = apstrSQL & "更新日付) "
		apstrSQL = apstrSQL & " VALUES "
		apstrSQL = apstrSQL & "(" & aplngLogonKigyoCd & ","
		apstrSQL = apstrSQL & aplngCampaignCd & ","
		apstrSQL = apstrSQL & "'" & apstrCampaignNm & "',"
		apstrSQL = apstrSQL & "'" & apstrReqDate_F & "',"
		apstrSQL = apstrSQL & "'" & apstrReqDate_T & "',"
		apstrSQL = apstrSQL & apintReqMenuTenpoCd & ","
		apstrSQL = apstrSQL & "'" & apstrSvrUserId & "',"	
		apstrSQL = apstrSQL & "'" & cfSetDatetime() & "')"	
		
		'SQL実行
		if Not(asExeCute(apstrSQL,"asUpdate",true)) then
			call asDispHTML(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			exit sub
		end if
	
	
	elseif (pPhase = P_PHASE_UPDATE_CAMPAIN) then
	'------------------
	'キャンペーン選択時
	'------------------
	
		'②M_ｷｬﾝﾍﾟｰﾝ設定⇒M_履歴_ｷｬﾝﾍﾟｰﾝ設定
		Call asInsertSql_Rireki()

		'SQL実行
		if Not(asExeCute(apstrSQL,"asUpdate",false)) then
			call asDispHTML(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			exit sub
		end if
		
		'③M_ｷｬﾝﾍﾟｰﾝ設定・更新
		apstrSQL ="UPDATE M_ｷｬﾝﾍﾟｰﾝ設定 SET "
		apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝ名 = '" & apstrCampaignNm & "',"
		apstrSQL = apstrSQL & "開始日 = '" & apstrReqDate_F & "',"
		apstrSQL = apstrSQL & "終了日 = '" & apstrReqDate_T & "',"
		apstrSQL = apstrSQL & "参照店舗CD = " & apintReqMenuTenpoCd & ","
		apstrSQL = apstrSQL & "ﾕｰｻﾞID ='" & apstrSvrUserId & "',"
		apstrSQL = apstrSQL & "更新日付 = '" & cfSetDatetime() & "'"
		
		apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
		apstrSQL = apstrSQL & " AND ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd

		'SQL実行
		if Not(asExeCute(apstrSQL,"asUpdate",true)) then
			call asDispHTML(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			exit sub
		end if

		
	end if
	
'****************************
'     店舗CD=0のデータ
'****************************
	
	if (pPhase = P_PHASE_UPDATE_CAMPAIN) then
	'------------------
	'キャンペーン選択時
	'------------------
	
		'④M_ｷｬﾝﾍﾟｰﾝ設定詳細⇒M_履歴_ｷｬﾝﾍﾟｰﾝ設定詳細(店舗CD=0）
		Call asInsertSql_RirekiShosai(0)

		'SQL実行
		if Not(asExeCute(apstrSQL,"asUpdate",false)) then
			call asDispHTML(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			exit sub
		end if

		'⑤M_ｷｬﾝﾍﾟｰﾝ設定詳細・削除（店舗CD=0）
		Call asDeleteSql_Shosai(0)
		
		'SQL実行
		if Not(asExeCute(apstrSQL,"asUpdate",true)) then
			call asDispHTML(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			exit sub
		end if


	end if
	
	if (pPhase <> P_PHASE_UPDATE_TENPO) then
	'店舗選択以外
	
		'****************************
		'   メニュー件数分ループ処理
		'****************************
		for aplngIdx_m = 0 to apintReqMenuCnt - 1
			
			'⑥M_ｷｬﾝﾍﾟｰﾝ設定詳細・登録（店舗CD=0）
			apstrSQL ="INSERT INTO M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
			apstrSQL = apstrSQL & "(企業CD, "
			apstrSQL = apstrSQL & "店舗CD, "
			apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
			apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "
			apstrSQL = apstrSQL & "目標販売数, "
			apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
			apstrSQL = apstrSQL & "更新日付) "
			apstrSQL = apstrSQL & " VALUES ("
			apstrSQL = apstrSQL & aplngLogonKigyoCd & ","
			apstrSQL = apstrSQL & "0,"
			apstrSQL = apstrSQL & aplngCampaignCd & ","
			apstrSQL = apstrSQL & "'" & arrMenuCd(aplngIdx_m) & "',"
			
			if (arrHanbaisu(aplngIdx_m) = "") then
				apstrSQL = apstrSQL & "0,"
			else
				apstrSQL = apstrSQL & arrHanbaisu(aplngIdx_m) & ","
			end if
			
			apstrSQL = apstrSQL & "'" & apstrSvrUserId & "',"	
			apstrSQL = apstrSQL & "'" & cfSetDatetime() & "')"	

			'SQL実行
			if Not(asExeCute(apstrSQL,"asUpdate",true)) then
				call asDispHTML(99)
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				exit sub
			end if

			
		next
	
	end if
	
	Redim arrUpdateCnt(apintReqTenpoCnt - 1)
	
	'****************************
	'    店舗件数分ループ処理
	'****************************
	for aplngIdx_t = 0 to apintReqTenpoCnt - 1
	
		'キャンペーン選択の場合のみ、メニュー反映チェックありの分だけ登録
		if (arrTenpoChk(aplngIdx_t) = "false") then
				xUpMenuCnt = 0
		else
			
			'⑦M_ｷｬﾝﾍﾟｰﾝ設定詳細⇒M_履歴_ｷｬﾝﾍﾟｰﾝ設定詳細(店舗CD）
			Call asInsertSql_RirekiShosai(arrTenpoCd(aplngIdx_t))

			'SQL実行
			if Not(asExeCute(apstrSQL,"asUpdate",false)) then
				call asDispHTML(99)
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				exit sub
			end if


			'⑧M_ｷｬﾝﾍﾟｰﾝ設定詳細・削除（店舗CD）
			Call asDeleteSql_Shosai(arrTenpoCd(aplngIdx_t))

			'SQL実行
			if Not(asExeCute(apstrSQL,"asUpdate",true)) then
				call asDispHTML(99)
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				exit sub
			end if

	
			'店舗ﾒﾆｭｰの存在チェック
			apstrSQL = ""
			apstrSQL = apstrSQL & " SELECT count(企業CD) "
			apstrSQL = apstrSQL & " FROM M_店舗ﾒﾆｭｰ "
			apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
			apstrSQL = apstrSQL & " AND   店舗CD = " & arrTenpoCd(aplngIdx_t)
 
			Select Case cfGetSearchData(apstrSQL,xCnt,false)
				Case SQL_NG
					'ｴﾗｰ
					Call asDispHTML(SQL_NG)
					Call csOutputLogTxt(Err.Number, "asUpdate(toroku.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error",apstrPgID)
					exit sub
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
			End Select	
			
			xUpMenuCnt = 0

			'****************************
			'   メニュー件数分ループ処理
			'****************************
			for aplngIdx_m = 0 to apintReqMenuCnt - 1
			
				'⑨M_ｷｬﾝﾍﾟｰﾝ設定詳細・登録（店舗CD）
				apstrSQL ="INSERT INTO M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
				apstrSQL = apstrSQL & "(企業CD, "
				apstrSQL = apstrSQL & "店舗CD, "
				apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
				apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "
				apstrSQL = apstrSQL & "目標販売数, "
				apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
				apstrSQL = apstrSQL & "更新日付) "
				apstrSQL = apstrSQL & " SELECT "
				apstrSQL = apstrSQL & aplngLogonKigyoCd & ","
				apstrSQL = apstrSQL & arrTenpoCd(aplngIdx_t) & ","
				apstrSQL = apstrSQL & aplngCampaignCd & ","
				apstrSQL = apstrSQL & "ﾒﾆｭｰCD,"
						
				if (arrHanbaisu(aplngIdx_m) = "") then
					apstrSQL = apstrSQL & "0,"
				else
					apstrSQL = apstrSQL & arrHanbaisu(aplngIdx_m) & ","
				end if
						
				apstrSQL = apstrSQL & "'" & apstrSvrUserId & "',"
				apstrSQL = apstrSQL & "'" & cfSetDatetime() & "' "
						
				if (xCnt = "0") then
				'【M_ﾒﾆｭｰ】
					apstrSQL = apstrSQL & "FROM M_ﾒﾆｭｰ "
					apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
					apstrSQL = apstrSQL & " AND   業態CD = "
					apstrSQL = apstrSQL & " (SELECT 業態CD "
					apstrSQL = apstrSQL & "  FROM M_店舗 WHERE 企業CD = " & aplngLogonKigyoCd
					apstrSQL = apstrSQL & "  AND 店舗CD = " & arrTenpoCd(aplngIdx_t) & ") "
				else
				'【M_店舗ﾒﾆｭｰ】
					apstrSQL = apstrSQL & "FROM M_店舗ﾒﾆｭｰ "
					apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
					apstrSQL = apstrSQL & " AND 店舗CD = " & arrTenpoCd(aplngIdx_t) 
				end if

				apstrSQL = apstrSQL & " AND ﾒﾆｭｰCD = '" & arrMenuCd(aplngIdx_m) & "' "
				'apstrSQL = apstrSQL & " AND 予約日 <= '" & apstrReqDate_F & "' "
				'apstrSQL = apstrSQL & " AND 終了日 >  '" & apstrReqDate_T & "' "
				apstrSQL = apstrSQL & " AND NOT (予約日 > '" & apstrReqDate_T & "' "
				apstrSQL = apstrSQL & " OR       終了日 < '" & apstrReqDate_F & "')"
				
				'SQL実行
				objConn.EXECUTE apstrSQL,xRecCnt

				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Call csOutputLogTxt(Err.Number, "asUpdate(toroku.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error",apstrPgID)
					call asDispHTML(99)
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					exit sub
				else
					CALL csInsLog(1,apstrSQL,xRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if	

				xUpMenuCnt = xUpMenuCnt + xRecCnt
						
			next
				
		end if
	
		'店舗別登録メニュー件数セット
		arrUpdateCnt(aplngIdx_t) = xUpMenuCnt

	next  	


	'キャンペーン選択時のみ、非表示の店舗データを削除
	if (pPhase = P_PHASE_UPDATE_CAMPAIN) then
		
		'⑩M_ｷｬﾝﾍﾟｰﾝ設定詳細⇒M_履歴_ｷｬﾝﾍﾟｰﾝ設定詳細(画面表示店舗CD以外）
		apstrSQL = "INSERT INTO M_履歴_ｷｬﾝﾍﾟｰﾝ設定詳細 "
		apstrSQL = apstrSQL & "(変更日付, "
		apstrSQL = apstrSQL & "企業CD, "
		apstrSQL = apstrSQL & "店舗CD, "
		apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
		apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "
		apstrSQL = apstrSQL & "目標販売数, "
		apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
		apstrSQL = apstrSQL & "更新日付) "
		apstrSQL = apstrSQL & " SELECT "
		apstrSQL = apstrSQL & "'" & cfSetDatetime() & "', "
		apstrSQL = apstrSQL & "企業CD, "
		apstrSQL = apstrSQL & "店舗CD, "
		apstrSQL = apstrSQL & "ｷｬﾝﾍﾟｰﾝCD, "
		apstrSQL = apstrSQL & "ﾒﾆｭｰCD, "
		apstrSQL = apstrSQL & "目標販売数, "
		apstrSQL = apstrSQL & "ﾕｰｻﾞID, "
		apstrSQL = apstrSQL & "更新日付 "
		apstrSQL = apstrSQL & "FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
		apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
		apstrSQL = apstrSQL & " AND ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd
		apstrSQL = apstrSQL & " AND 店舗CD <> 0 "
		
		if (apintReqTenpoCnt <> 0) then
			apstrSQL = apstrSQL & " AND 店舗CD NOT IN (" & apintArrTenpoCd & ")"
		end if

		'SQL実行
		if Not(asExeCute(apstrSQL,"asUpdate",false)) then
			call asDispHTML(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			exit sub
		end if

		'⑧M_ｷｬﾝﾍﾟｰﾝ設定詳細・削除（画面表示店舗CD以外）
		apstrSQL ="DELETE FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
		apstrSQL = apstrSQL & " WHERE 企業CD = " & aplngLogonKigyoCd
		apstrSQL = apstrSQL & " AND   ｷｬﾝﾍﾟｰﾝCD = " & aplngCampaignCd
		apstrSQL = apstrSQL & " AND 店舗CD <> 0 "
		
		if (apintReqTenpoCnt <> 0) then
			apstrSQL = apstrSQL & " AND 店舗CD NOT IN (" & apintArrTenpoCd & ")"
		end if
		
		'SQL実行
		if Not(asExeCute(apstrSQL,"asUpdate",true)) then
			call asDispHTML(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			exit sub
		end if

	end if

	'ｺﾐｯﾄ
	objConn.CommitTrans	
	
	call asDispHTML(pPhase)
	
	
end Sub
%>


<%
Sub asMakeHtmlCalender(pYearF,pMonthF,pDayF,pYearT,pMonthT,pDayT)
'************************************************************************
'*  関数名　　: Sub asMakeHtmlCalender() 
'*  機能概要　: 参照店舗データ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************

%>
		<!-- ■FROM■ -->
		<!-- 年 -->
		<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value='<%=pYearF%>' maxlength="4" onchange="afGetYoubi_F();">年
		<!--月-->
		<select size="1" id="idFromMonth" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_F();">
		<%
		for aplngIdx = 1 to 12
			if aplngIdx = pMonthF then%>
				<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
			<%else%>
				<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
			end if
		next 
		%>
		</select>
		月
		<!--日-->
		<select size="1" id="idFromDay" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_F();">
		<%
		for aplngIdx = 1 to 31
			if aplngIdx = pDayF then%>
				<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
			<%else%>
				<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
			end if
		next 
		%>
		</select>
		日
		<!-- カレンダー -->	
		<!--曜日-->
		<font id="idFromYoubi"></font>&nbsp;
		<!-- カレンダー -->
		<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
			onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', 'キャンペーン期間From', '', afGetYoubi_F, '1900', '2999', 200, 100);">
		<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		～
		<!-- ■TO■ -->
		<!-- 年 -->
		<input type="text" id="idToYear" name="selToYear" class="txtNum4" value='<%=pYearT%>' maxlength="4" onchange="afGetYoubi_T();">年
		<!--月-->
		<select size="1" id="idToMonth" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_T();">
		<%
		
		for aplngIdx = 1 to  12
			if aplngIdx = pMonthT then%>
				<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
			<%else%>
				<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
			end if
		next 
		%>
		</select>
		月
		<!--日-->
		<select size="1" id="idToDay" name="selToDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_T();">
		<%
		for aplngIdx = 1 to 31
			if aplngIdx = pDayT then%>
				<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
			<%else%>
				<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
			end if
		next 
		%>
		</select>
		日
		<!--曜日-->
		<font id="idToYoubi"></font>&nbsp;
		<!-- カレンダー -->
		<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
			onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', 'キャンペーン期間To', '', afGetYoubi_T, '1900', '2999', 200, 100);">
		<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">

<%
end Sub
%>

<%
Sub asMakeTorokuHTML(pMode)
'************************************************************************
'*  関数名　　: Sub asMakeTorokuHTML(pMode) 
'*  機能概要　: 明細HTML作成
'*  引数　　　: pMode: 0 新規登録画面 / 1 重複チェックNG画面
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
dim aplngIdx
Dim apintYearF
Dim apintMonthF
Dim apintDayF
Dim apintYearT
Dim apintMonthT
Dim apintDayT

Dim xDateF
Dim xDateT

	
	if (pMode = 0) then
		'新規登録時はシステム日付
		xDateF = Left(apstrSysDate, 10)
		xDateT = Left(apstrSysDate, 10)

		'開始日
		apintYearF = cint(left(xDateF,4))
		apintMonthF = cint(mid(xDateF,6,2))
		apintDayF = cint(right(xDateF,2))
				
		'終了日
		apintYearT = cint(left(xDateT,4))
		apintMonthT = cint(mid(xDateT,6,2))
		apintDayT = cint(right(xDateT,2))
	
	else
		'開始日
        apintYearF = CInt(Request("YearF"))
        apintMonthF = CInt(Request("MonthF"))
        apintDayF = CInt(Request("DayF"))

       '終了日
        apintYearT = CInt(Request("YearT"))
        apintMonthT = CInt(Request("MonthT"))
        apintDayT = CInt(Request("DayT"))
	
	end if
	
	
%>

	
<!-- 明細部 -->
	<br>

	<form name="frmToroku">
		<table width="940px" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<col width="100px" />
			<col width="300px" />
			<col width="540px" />
		</colgroup>

		<tr>
			<td class="forMessage" colspan="3"><%=apstrErrMsg%></td>
		</tr>
		
		<!-- タイトル部 -->
		<tr>
			<td class="cell_header cell_center">キャンペーンCD</td>
			<td class="cell_header cell_center">キャンペーン名</td>
			<td class="cell_header cell_center">キャンペーン期間</td>
		</tr>
		<tr>
			<!-- キャンペーンコード -->
			<td class="cell_field cell_center">
				<input type="text" name="txtCode" maxlength="8" class="txtNum8" value="<%=aplngCampaignCd%>">
			</td>

			<!-- キャンペーン名 -->
			<td class="cell_field">
				<input type="text" name="txtName" maxlength="50" class="txt_100per" value="<%=apstrCampaignNm%>">
			</td>
			
			<!-- キャンペーン期間 -->
			<td class="cell_field">
				<% Call asMakeHtmlCalender(apintYearF,apintMonthF,apintDayF,apintYearT,apintMonthT,apintDayT)%>
			</td>
		</tr>
		</table>
		<br>
		
		<table width="940px">
		<tr>
				<td width="100px" class="cell_header cell_center">メニュー参照店舗</td>
				<td width="300px" class="cell_field">
				<select size="1" id="selMenuTepo" name="selMenuTepo" class="sel_100per">

					<%for aplngIdx = 0 to apstrMenuTenpoCnt -1 %>
						<option value="<%=apstrMenuTenpoData(0,aplngIdx)%>"
						<% If CInt(apintReqMenuTenpoCd) = CInt(apstrMenuTenpoData(0,aplngIdx)) Then Response.Write("selected") End If%>>
						<%=apstrMenuTenpoData(1,aplngIdx)%>
						</option>
					<%next%>

				</select>	
				
			</td>
			<td width="540px">		
				<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
				     onclick="frmToroku.reset();afGetYoubi_F();afGetYoubi_T();if (frmMeisai.menuCnt.value != '0') {afLoadMenu();}" />
			</td>
		</tr>
		</table>
	
		<!-- 隠し項目 -->
		<input type="hidden" name="phase" value="<%=apintPhase%>">
		<input type="hidden" name="hidErrFlg" value="">
		<input type="hidden" name="hidMessage" value="<%=apstrErrMsg%>">
		
		</form>
		<br>
		
		<form name="frmMeisai">
		<table width="940px">
			<tr>
				<td width="500px" valign="top" align="left">
				
				<!-- メニュー -->
				
					<table>
					<tr>
						<td>			
							<!-- 追加ﾎﾞﾀﾝ -->
							<img src="<% = G_CON_IMG_BTN_SUB_ADD_MENU %>" id="imgSubClear" alt="メニュー追加" class="img_right img_button MenuSearchAreaOpener"
							     onclick="afOpenMenuPopup();" />
						</td>
					</tr>	
					</table>
					
				<div id="divMenuTable">
					<table id="idTblMenu" width="490px">
					<colgroup>
						<col width="100px" />
						<col width="240px" />
						<col width="90px" />
						<col width="60px" />
					</colgroup>
					
						<tr>
							<td class="cell_header cell_center">メニューCD</td>
							<td class="cell_header cell_center">メニュー名</td>
							<td class="cell_header cell_center">目標販売数</td>
							<td class="cell_header cell_center">選択</td>
						</tr>
						
				
					<%for aplngIdx = 0 to apintReqMenuCnt -1 %>
				
						<tr>
							<!-- ﾒﾆｭｰCD -->
							<td class="cell_field cell_right">
								<label id="lblMenuCd<% = aplngIdx %>"><%=arrMenuCd(aplngIdx)%></label>
							</td>
							<!-- ﾒﾆｭｰ名 -->
							<td class="cell_field">
								<label id="lblMenuNm<% = aplngIdx %>"><%=arrMenuNm(aplngIdx)%></label>
							</td>
							<!-- 目標販売数 -->
							<td class="cell_field cell_center">
								<input type="text" id="idHanbaisu<% = aplngIdx %>" name="hanbaisu<% = aplngIdx %>" class="txtNum8" 
								value='<%=arrHanbaisu(aplngIdx)%>' maxlength="8">
							</td>
							<!-- 解除ボタン -->
							<td class="cell_field cell_center">
								<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" id="imgMenuClear<% = aplngIdx %>" alt="解除" class="img_right img_button"
								     onclick="afOnclickMenuReleseBtn(this);" />
							</td>
						</tr>
					
					<%next%>							

					</table>				
				</div>
				
					<!-- ﾒﾆｭｰ表示件数 -->
					<input type="hidden" id="idMenuCnt" name="menuCnt" value="<%=apintReqMenuCnt%>">
					
					<!-- 反映ボタン押下後のﾒﾆｭｰ件数 -->
					<input type="hidden" id="idMenuAllCnt" name="menuAllCnt" value="<%=apintReqMenuCnt%>">
					
					<!-- ﾒﾆｭｰ検索で選択済ﾁｪｯｸﾎﾞｯｸｽ値-->
					<input type="hidden" name="hidChkMenuCd">
					<input type="hidden" name="hidChkMenuNm">
					
				</td>
				<td width="440px" valign="top">
				<!-- 店舗 -->
					<table width="440px">
					<tr>
						<td>			
							<!-- 追加ﾎﾞﾀﾝ -->
							<img src="<% = G_CON_IMG_BTN_SUB_ADD_TENPO %>" id="imgTenpoAdd" alt="店舗追加" class="img_left img_button TenpoSearchAreaOpener_C"
							     onclick="afOpenTenpoPopup();" />
						</td>
					</tr>	
					</table>					
				
					<table id="idTblTenpo" width="440px">
					<colgroup>
						<col width="80px" />
						<col width="230px" />
						<col width="50px" />
						<col width="80px" />
					</colgroup>
					
					<tr>
						<td class="cell_header cell_center">店舗CD</td>
						<td class="cell_header cell_center">店舗名</td>
						<td class="cell_header cell_center">選択</td>
						<td></td>
					</tr>
					
					<%for aplngIdx = 0 to apintReqTenpoCnt -1%>
				
						<tr>
							<!-- 店舗CD -->
							<td class="cell_field cell_right">
								<label id="lblTenpoCd<% = aplngIdx %>"><%=arrTenpoCd(aplngIdx)%></label>
							</td>
							<!-- 店舗名 -->
							<td class="cell_field">
								<label id="lblTenpoNm<% = aplngIdx %>"><%=arrTenpoNm(aplngIdx)%></label>
							</td>
							<!-- 解除ボタン -->
							<td class="cell_field cell_center">
								<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" id="imgTenpoClear<% = aplngIdx %>" alt="解除" class="img_right img_button"
								     onclick="afOnclickTenpoReleseBtn(this);" />
								
							</td>
							<td></td>
						</tr>
					
					<%next%>					
					
					
					<!-- 店舗表示件数 -->
					<input type="hidden" id="idTenpoCnt" name="idTenpoCnt" value="<% = apintReqTenpoCnt %>">
					
					<!-- 反映ボタン押下後の店舗件数 -->
					<input type="hidden" id="idTenpoAllCnt" name="idTenpoAllCnt" value="<% = apintReqTenpoCnt %>">
					
					<!-- 店舗検索で選択済ﾁｪｯｸﾎﾞｯｸｽ値-->
					<input type="hidden" name="hidChkTenpoCd">
					<input type="hidden" name="hidChkTenpoNm">
					
					</table>
				</td>
			</tr>
		</table>
	</form>			


<%
end sub
%>

<%
Sub asMakeUpdateHTML()
'************************************************************************
'*  関数名　　: Sub asMakeUpdateHTML() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
dim aplngIdx
Dim apintYearF
Dim apintMonthF
Dim apintDayF
Dim apintYearT
Dim apintMonthT
Dim apintDayT

Dim xDateF	
Dim xDateT	

	xDateF = apstrReqDate_F
	xDateT = apstrReqDate_T

	'開始日
	apintYearF = cint(left(xDateF,4))
	apintMonthF = cint(mid(xDateF,6,2))
	apintDayF = cint(right(xDateF,2))
		
	'終了日
	apintYearT = cint(left(xDateT,4))
	apintMonthT = cint(mid(xDateT,6,2))
	apintDayT = cint(right(xDateT,2))
	
	
%>
	<br>
	<form name="frmToroku">
		<table width="940px" class="tbl_radius tbl_shadow tbl_center">
		<colgroup>
			<col width="100px" />
			<col width="300px" />
			<col width="540px" />
		</colgroup>

		<tr>
			<td class="forMessage" colspan="3"><%=apstrErrMsg%></td>
		</tr>
		
		<!-- タイトル部 -->
		<tr>
			<td class="cell_header cell_center">キャンペーンCD</td>
			<td class="cell_header cell_center">キャンペーン名</td>
			<td class="cell_header cell_center">キャンペーン期間</td>
		</tr>
		<tr>
			<!-- キャンペーンコード -->			
			<%if (apintPhase <> P_PHASE_COPY) then 
			'複写登録以外：ラベル
			%>
				<td class="cell_field">
					<%=aplngCampaignCd%>
					<input type="hidden" name="txtCode" value="<%=aplngCampaignCd%>">
				</td>
			<%else %>
				<td class="cell_field cell_center">
					<input type="text" name="txtCode" maxlength="8" class="txtNum8" value="<%=aplngCampaignCd%>">
				</td>
			<%end if %>	


			<!-- キャンペーン名 -->
			<%if (apintPhase <> P_PHASE_SELECT_TENPO) then 
			'店舗選択以外：テキストボックス
			%>
				<td class="cell_field cell_center">
					<input type="text" name="txtName" maxlength="50" class="txt_100per" value="<%=apstrCampaignNm%>">
			<%else %>
				<td class="cell_field">
					<%=apstrCampaignNm%>
					<input type="hidden" name="txtName" value="<%=apstrCampaignNm%>">
			<%end if %>					
			</td>
			
			<!-- キャンペーン期間 -->
			<td class="cell_field cell_center">
			<%if (apintPhase <> P_PHASE_SELECT_TENPO) then 
			'店舗選択以外：テキストボックス
			%>
				<% Call asMakeHtmlCalender(apintYearF,apintMonthF,apintDayF,apintYearT,apintMonthT,apintDayT)%>
			<%else%>
				<%= Left(apstrReqDate_F,4) %>年<%= Mid(apstrReqDate_F,6,2) %>月
				<%= Right(apstrReqDate_F,2) %>日(<%=Format(apstrReqDate_F,"aaa")%>)～
				<%= Left(apstrReqDate_T,4) %>年<%= Mid(apstrReqDate_T,6,2) %>月
				<%= Right(apstrReqDate_T,2) %>日(<%=Format(apstrReqDate_T,"aaa")%>)
				<input type="hidden" id="idFromYear"  name="selFromYear" value="<%=left(xDateF,4)%>">
				<input type="hidden" id="idFromMonth"  name="selFromMonth" value="<%=mid(xDateF,6,2)%>">
				<input type="hidden" id="idFromDay"  name="selFromDay" value="<%=right(xDateF,2)%>">
				<input type="hidden" id="idToYear"  name="selToYear" value="<%=left(xDateT,4)%>">
				<input type="hidden" id="idToMonth"  name="selToMonth" value="<%=mid(xDateT,6,2)%>">
				<input type="hidden" id="idToDay"  name="selToDay" value="<%=right(xDateT,2)%>">
			
			<%end if %>	
				
			</td>
		</tr>
		</table>
		<br>
		
		<%if (apintPhase <> P_PHASE_SELECT_TENPO ) then 
		'店舗リンク押下時はメニュー参照店舗を表示しない
		%>
		
			<table width="940px">
			<tr>
				<td width="100px" class="cell_header cell_center" >メニュー参照店舗</td>
				<td width="300px" class="cell_field">
					<select size="1" id="selMenuTepo" name="selMenuTepo" class="sel_100per">
				
						<%for aplngIdx = 0 to apstrMenuTenpoCnt -1 %>
							<option value="<%=apstrMenuTenpoData(0,aplngIdx)%>"
							<% If CInt(apintReqMenuTenpoCd) = CInt(apstrMenuTenpoData(0,aplngIdx)) Then Response.Write("selected") End If%>>
							<%=apstrMenuTenpoData(1,aplngIdx)%>
							</option>
						<%next%>

					</select>
					<input type="hidden" id="hidselMenuTepo"  name="hidselMenuTepo" value="<%=apintReqMenuTenpoCd%>">
				
				</td>
				<td width="540px">			
					<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
					<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
					     onclick="frmToroku.reset();afGetYoubi_F();afGetYoubi_T();if (frmMeisai.menuCnt.value != '0') {afLoadMenu();}" />
				</td>
			</tr>
			</table>
		<%else %>
		
			<input type="hidden" id="selMenuTepo" name="selMenuTepo" value="<%=apintReqMenuTenpoCd%>">
		
		<%end if %>
	
		<!-- 隠し項目 -->
		<input type="hidden" name="phase" value="<%=apintPhase%>">
		<input type="hidden" name="hidErrFlg" value="">
		<input type="hidden" name="hidMessage" value="<%=apstrErrMsg%>">
		
		</form>
		<br>
		
		<form name="frmMeisai">
		<table width="940px">
			<tr>
				<td width="500px" valign="top" align="left">
				<!-- メニュー -->
					<table height="30px">
					<tr>
						<td>			
							<!-- 追加ﾎﾞﾀﾝ -->
							<img src="<% = G_CON_IMG_BTN_SUB_ADD_MENU %>" id="imgSubClear" alt="メニュー追加" class="img_right img_button MenuSearchAreaOpener"
							     onclick="afOpenMenuPopup();" />
						</td>
					</tr>	
					</table>	
					
				<div id="divMenuTable">
					<table id="idTblMenu" width="490px">
					<colgroup>
						<col width="100px" />
						<col width="240px" />
						<col width="90px" />
						<col width="60px" />
					</colgroup>
					
						<tr>
							<td class="cell_header cell_center">メニューCD</td>
							<td class="cell_header cell_center">メニュー名</td>
							<td class="cell_header cell_center">目標販売数</td>
							<td class="cell_header cell_center">選択</td>
						</tr>
					
						<%for aplngIdx = 0 to apstrMenuCnt -1 %>
				
							<tr>
								<!-- ﾒﾆｭｰCD -->
								<td class="cell_field cell_right">
									<label id="lblMenuCd<% = aplngIdx %>"><%=apstrMenuData(P_CON_COL_MENUCD,aplngIdx)%></label>
								</td>
								<!-- ﾒﾆｭｰ名 -->
								<td class="cell_field">
									<label id="lblMenuNm<% = aplngIdx %>"><%=apstrMenuData(P_CON_COL_MENUNM,aplngIdx)%></label>
								</td>
								<!-- 目標販売数 -->
								<td class="cell_field cell_center">
									<input type="text" id="idHanbaisu<% = aplngIdx %>" name="hanbaisu<% = aplngIdx %>" class="txtNum8" 
									value='<%=apstrMenuData(P_CON_COL_HANBAISU,aplngIdx)%>' maxlength="8">
								</td>
								<!-- 解除ボタン -->
								<td class="cell_field cell_center">
									<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" id="imgMenuClear<% = aplngIdx %>" alt="解除" class="img_right img_button"
									     onclick="afOnclickMenuReleseBtn(this);" />
								</td>
							</tr>
					
						<%next%>
					</table>
					
				</div>			
				
					<!-- ﾒﾆｭｰ表示件数 -->
					<input type="hidden" id="idMenuCnt" name="menuCnt" value="<% = apstrMenuCnt %>">
					
					<!-- 反映ボタン押下後のﾒﾆｭｰ件数 -->
					<input type="hidden" id="idMenuAllCnt" name="menuAllCnt" value="<% = apstrMenuCnt %>">
					
					<!-- ﾒﾆｭｰ検索で選択済ﾁｪｯｸﾎﾞｯｸｽ値-->
					<input type="hidden" name="hidChkMenuCd">
					<input type="hidden" name="hidChkMenuNm">
					
				</td>
				
			<%if (apintPhase <> P_PHASE_SELECT_TENPO ) then 
			'店舗リンク押下時は店舗テーブルを表示しない
			%>			
				<td width="440px" valign="top">
				<!-- 店舗 -->
				
					<table width="440px" height="30px">
					<colgroup>
						<col width="60px" />
						<col width="80px"/>
						<col />
					</colgroup>
					<tr>
						<td>			
							<!-- 追加ﾎﾞﾀﾝ -->
							<img src="<% = G_CON_IMG_BTN_SUB_ADD_TENPO %>" id="imgTenpoAdd" alt="店舗追加" class="img_button img_left TenpoSearchAreaOpener_C"
							     onclick="afOpenTenpoPopup();" />
						</td>
						<%if (apintPhase <> P_PHASE_COPY) then %>
							<td>
								<!-- 全選択ﾎﾞﾀﾝ -->
								<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgTenpoSelAll" alt="全選択" class="img_button img_left"
								     onclick="afMenuHaneiCheckBox_AllCheck();" />
							</td>			
							<td>
								<!-- 全解除ﾎﾞﾀﾝ -->
								<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgTenpoSelAllCancel" alt="全解除" class="img_button img_left"
								     onclick="afMenuHaneiCheckBox_AllCheckOff();" />
							</td>
						
						<%else%>
							<td></td><td></td>
						<%end if%>
					</tr>	
					</table>					
				

					<table id="idTblTenpo" width="440px">
					<colgroup>
						<col width="70px" />
						<col width="230px" />
						<col width="50px" />
						<col width="90px" />
					</colgroup>
					
					<tr>
						<td class="cell_header cell_center">店舗CD</td>
						<td class="cell_header cell_center">店舗名</td>
						<td class="cell_header cell_center">選択</td>
						<%if (apintPhase <> P_PHASE_COPY ) then %>
							<td class="cell_header cell_center">メニュー反映</td>
						<%else%>
							<td></td>
						<%end if%>
					</tr>
					
					<%for aplngIdx = 0 to apstrTenpoCnt -1 %>
				
						<tr>
							<!-- 店舗CD -->
							<td class="cell_field cell_right">
								<label id="lblTenpoCd<% = aplngIdx %>"><%=apstrTenpoData(P_CON_COL_TENPOCD,aplngIdx)%></label>
							</td>
							<!-- 店舗名 -->
							<td class="cell_field">
								<label id="lblTenpoNm<% = aplngIdx %>"><%=apstrTenpoData(P_CON_COL_TENPONM,aplngIdx)%></label>
							</td>
							<!-- 解除ボタン -->
							<td class="cell_field cell_center">
								<img src="<% = G_CON_IMG_BTN_SUB_REMOVE %>" id="imgTenpoClear<% = aplngIdx %>" alt="解除" class="img_right img_button"
								     onclick="afOnclickTenpoReleseBtn(this);" />

								
							</td>
							<!-- メニュー反映 -->
							<%if (apintPhase <> P_PHASE_COPY ) then %>
							<td class="cell_field cell_center">
								<input type="checkbox" id="idChkTenpo<% = aplngIdx %>" checked>
							<%else%>
							<td>
							<%end if%>
							</td>							
						</tr>
					
					<%next%>
					
					<!-- 店舗検索で選択済ﾁｪｯｸﾎﾞｯｸｽ値-->
					<input type="hidden" name="hidChkTenpoCd">
					<input type="hidden" name="hidChkTenpoNm">
					
					</table>
				</td>
			
			<%else%>
			
					<!-- 店舗CD -->
					<input type="hidden" id="lblTenpoCd0" value="<% = apintReqMenuTenpoCd %>">
					<!-- 店舗名 -->
					<input type="hidden" id="lblTenpoNm0" value="<% = apstrReqTenpoNm %>">
			
			
			<%end if%>
			
			<!-- 店舗表示件数 -->
			<input type="hidden" id="idTenpoCnt" name="idTenpoCnt" value="<% = apstrTenpoCnt %>">
							
			<!-- 反映ボタン押下後の店舗件数 -->
			<input type="hidden" id="idTenpoAllCnt" name="idTenpoAllCnt" value="<% = apstrTenpoCnt %>">
			
			</tr>
		</table>
		
	</form>			

<%
end sub
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xMsg  'メッセージ
Dim xIdx

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007
		
	case P_PHASE_UPDATE_INSERT,P_PHASE_UPDATE_COPY
		xMsg = "登録が完了しました。"
		
	case P_PHASE_UPDATE_CAMPAIN,P_PHASE_UPDATE_TENPO
		xMsg = "更新が完了しました。"
		
	case P_PHASE_DELETE
		xMsg = "削除が完了しました。"
		
	case else
	'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select


	'HTML作成
%>
<body>
    <form name="frmToroku">
	<br>
	<table align="center" height="50px" width="400px">
	<tr align="center">
		<td nowrap align="center" colspan="3"><font color="red"><strong><%=xMsg%><strong></font></td>
	</tr>
	<%
	if (pErr = P_PHASE_UPDATE_INSERT) or (pErr = P_PHASE_UPDATE_COPY) or (pErr = P_PHASE_UPDATE_CAMPAIN) or (pErr = P_PHASE_UPDATE_TENPO) then
		for xIdx = 0 to apintReqTenpoCnt - 1
	%>	
			<tr align="center">
				<td nowrap align="left" width="220px" class="forMessage">
					<%=arrTenpoNm(xIdx)%>
				</td>
				<td nowrap align="left" width="120px" class="forMessage">
					設定メニュー数&nbsp;：
				</td>
				<td nowrap align="right" width="60px" class="forMessage">
					<%=arrUpdateCnt(xIdx)%>件
				</td>
			</tr>	
	<%	
		next
	end if
	
	%>

	</table>
	<!-- 隠し項目 -->
	<input type="hidden" name="phase" value="<%=pErr%>">
	<input type="hidden" name="hidMessage" value="">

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
Dim xMsg  'メッセージ
Dim xIdx

	select case pErr
	case SQL_DATA_NONE
	'「検索データはありませんでした」
		xMsg = MSG_INF007		
	case else
	'「処理がタイムアウトになりました<br>時間をおいて再度実行してください」
		xMsg = MSG_ERR001
	end select
%>
	<body>
	<form name="frmToroku">
	<div id="divTorokuTable">
		<br>
		<table align="center" height="50px" width="100%">
		<tr align="center">
			<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td>
		</tr>
	</div>
	<input type="hidden" name="hidErrFlg" value="1">
	</form>
<% end sub %>