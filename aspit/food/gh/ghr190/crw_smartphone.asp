<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = TRUE%>
<%
Response.Charset = "Shift_JIS"
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*	機能概要	: 入荷予定一覧のプレビュー画面を作成
'*	備考		:
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'*				: Rev 11.10.21 ﾏﾙﾁ端末対応(ｼﾞｰ/ｻﾞｰ/SVRも対応) by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
%>
<%
	'■ 変数宣言
	Dim apstrSysDate	'システム日付
	Dim apintPhase		'動作ﾌﾗｸﾞ(0:プレビュー押下遷移, 1:Exe正常終了, 2:店舗変更 3:明細からプレビュー 998:Exeデータ無し, 999:Exe内DBｴﾗｰ)


	Dim apintSessionID	'SESSIONID
	Dim apintPercent	'処理率
	Dim apstrSelYMD		'基点納品日
	
	Dim apstrTenpoSelect()		'店舗SelectBoxデータ
	Dim aplngTenpoSelectCnt		'店舗SelectBox総数
	Dim aplngSelTenpoList		'店舗SelectBox初期値
	Dim aplngSelTenpoIdx		'店舗SelectBoxｲﾝﾃﾞｯｸｽ
	Dim apstrKigyoName			'企業名称
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
	
	Dim apstrReportData()		'帳票データ
Const P_CON_SESSIONID	= 0
Const P_CON_CREATEDATE	= 1
Const P_CON_SHIIRECD	= 2
Const P_CON_SHIIRENAME	= 3
Const P_CON_KIGYOCD		= 4
Const P_CON_KIGYOCD_L	= 5
Const P_CON_KIGYONAME_L	= 6
Const P_CON_TENPOCD		= 7
Const P_CON_TENPONAME	= 8
Const P_CON_KIGYONAME_R	= 9
Const P_CON_BUMONCD		= 10
Const P_CON_BUMONNAME	= 11
Const P_CON_HEADDER_KEY	= 12
Const P_CON_HEADDER_CD	= 13
Const P_CON_HEADDER_NAME= 14
Const P_CON_HEADDER_NAME2 = 15
Const P_CON_MEISAI_KEY	= 16
Const P_CON_MEISAI_CD	= 17
Const P_CON_MEISAI_NAME	= 18
Const P_CON_TANNI		= 19
Const P_CON_HACCHU_COUNT= 20
Const P_CON_NOUHINBI	= 21
Const P_CON_NOUHIN_1	= 22
Const P_CON_NOUHIN_2	= 23
Const P_CON_NOUHIN_3	= 24
Const P_CON_NOUHIN_4	= 25
Const P_CON_NOUHIN_5	= 26
Const P_CON_NOUHIN_6	= 27
Const P_CON_NOUHIN_7	= 28
Const P_CON_KAMOKUCD	= 29
Const P_CON_KAMOKUNAME	= 30
Const P_CON_DAIBUNRUI	= 31
Const P_CON_CHUBUNRUI	= 32
Const P_CON_OUTPUTFLG	= 33
Const P_CON_TANKA_TANNI	= 34
Const P_CON_HACCHU_TANNI= 35
Const P_CON_HC_ID		= 36				'発注コメントID
Const P_CON_HC_NOUHINBI_HEADERKEY	= 37	'納品日ヘッダーキー
Const P_CON_HC_DISPFLG	= 38				'発注コメント表示フラグ
Const P_CON_HC_NOUHINBI	= 39				'発注コメント納品日
Const P_CON_HC			= 40				'発注コメント
Const P_CON_OUTPUTSUBSTANCEFLG	= 41		'出力内容フラグ
'42 発注コメント配送パターンCD
'43 発注コメント当日フラグ
Const P_CON_NOUHINBI_1	= 44				'納品日

	
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名		: asMain() 
'*	機能概要	: ﾒｲﾝ処理
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'プログラムIDチェック
	If Not afProgramIDChk Then Exit Sub
	
	'動作ﾌﾗｸﾞ取得
	apintPhase = CInt(Trim(CStr(Request("hidPhase"))))
	'システム日付
	apstrSysDate = Trim(CStr(Request("hidDateTime")))
	If apstrSysDate = "" Then
		apstrSysDate = cfSetDatetime()
	End If


	'SessionID
	apintSessionID = Request("hidSessionID")
	If apintSessionID = "" Then
		apintSessionID = Session.SessionID
	End If

	'基点納品日
	apstrSelYMD = Request("hidNouhinDay")

	Select Case apintPhase
		
		
		Case 0		'プレビュー押下遷移
			' 操作監視履歴に開始を記録
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(True, apstrSysDate)
			End If
			
			'ワークテーブル作成
			Call asRunExe()
		
		Case 998	'EXE処理終了:データ無し
			asDisplayMsg(1)
		
		Case 999	'EXE処理終了:エラー
			asDisplayMsg(99)
		
		Case Else	'EXE処理終了:正常終了
					
			'DB接続
			Call cfConnectDatabase
		
			'ワークデータの表示企業名を取得
			If Not afUpdateWkData() Then
				asDisplayMsg(99)
				Exit Sub
			End If
			
			'レポート表示
			If Not afOpneRpt() Then
				asDisplayMsg(99)
				Exit Sub
			End If

			'DB接続解除
			Call cfCloseDatabase
	
	End Select

End Sub

Sub asRunExe
'************************************************************************
'*  関数名		: Sub asRunExe
'*	機能概要	: WK作成処理のEXE起動
'*	引数		: なし
'*	備考		:
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
Dim xEXE
Dim xstrCommand
Dim xstrSelTenpo
Dim xHattyuCommentFlg
	
	'前画面入力値取得
	'引継店舗CD
	xstrSelTenpo = Trim(CStr(Request("selTenpo")))
	If CStr(xstrSelTenpo) = "0" Then
		xstrSelTenpo = "NOSELECT"
	End If
	'引継指定日
	apstrSelYMD = ""
	apstrSelYMD = apstrSelYMD & Trim(CStr(Request("selYear")))
	apstrSelYMD = apstrSelYMD & "/" & Right("00" & Trim(CStr(Request("selMonth"))), 2)
	apstrSelYMD = apstrSelYMD & "/" & Right("00" & Trim(CStr(Request("selDay"))), 2)
	
	'発注コメント
	'発注コメント表示にチェック かつ 出力順が"仕入先, ～ " かつ 表示内容が数量以外は、発注コメントは出力しない。
	If cfEqDeviceType(G_CON_DEVICE_TABLET)  Then
		if Trim(CStr(Request("hidHattyuCommentChkFlg"))) = "1" _
			and ((Trim(CStr(Request("hidOrder"))) = "4") or (Trim(CStr(Request("hidOrder"))) = "5") or (Trim(CStr(Request("hidOrder"))) = "6")) _
			and (Trim(CStr(Request("hidDispNaiyou"))) = "0") then
			xHattyuCommentFlg = 1
		else
			xHattyuCommentFlg = 0
		end if	
	end if
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then	
		if Trim(CStr(Request("hidHattyuCommentChkFlg"))) = "1" and (Trim(CStr(Request("hidOrder"))) = "4") and (Trim(CStr(Request("hidDispNaiyou"))) = "0") then
			xHattyuCommentFlg = 1
		else
			xHattyuCommentFlg = 0
		end if	
	end if
	
	'ghp190.exe に渡すパラメータ作成
	xstrCommand = ""
	xstrCommand = xstrCommand & CStr(Session("wk_ComCD"))					'自企業
	xstrCommand = xstrCommand & "," & Session.SessionID						'ｾｯｼｮﾝID
	xstrCommand = xstrCommand & "," & apstrSysDate							'作成日時
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidKubun")))		'出力区分(0:発注実績, 1:入荷予定)
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidTani")))		'表示単位(0:発注単位, 1:単価単位)
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidDisp")))		'食材CD表示
	xstrCommand = xstrCommand & "," & apstrSelYMD							'基点納品日
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("selKikan")))		'表示期間
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidDispNaiyou")))	'表示内容
	if Cstr(SESSION("PROCID")) = P_CON_SEE or Cstr(SESSION("PROCID")) = P_CON_SER then
		xstrCommand = xstrCommand & "," & clng(right(Trim(CStr(Request("selKigyo"))),8))		'企業CD
		if right(xstrSelTenpo,4) ="0000" then
			xstrCommand = xstrCommand & ",NOSELECT"									'店舗CD
		else
			xstrCommand = xstrCommand & "," & right(xstrSelTenpo,12)					'店舗CD
		end if
	else
		xstrCommand = xstrCommand & "," & Trim(CStr(Request("selKigyo")))		'企業CD
		xstrCommand = xstrCommand & "," & xstrSelTenpo							'店舗CD
	end if
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("selBumon")))		'部門CD
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("selKamoku")))		'科目CD
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("selShiire")))		'仕入先CD
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidOrder")))		'出力順
	xstrCommand = xstrCommand & "," & Session("LogonID")					'ﾛｸﾞｲﾝﾕｰｻﾞID
	xstrCommand = xstrCommand & "," & Session("PROCID")						'プログラムID
	xstrCommand = xstrCommand & "," & ASPIT_TYPE							'DB接続タイプ
	xstrCommand = xstrCommand & "," & xHattyuCommentFlg		'発注コメント表示フラグ(0:表示しない, 1:表示する)

	'ghp190.exe 起動コマンド
	xEXE="ghp190.exe " & xstrCommand

Dim xStyle
Dim xHikisuu
Dim xReturnAsp
	
	xStyle		= Replace(ORDER_STYLESHEET,"../../common/","")
	xReturnAsp	= "../gh/ghr190/crw_smartphone.asp"
	xHikisuu	= "hidOrder=" & Request("hidOrder")
	xHikisuu	= xHikisuu & ",selKikan=" & Request("selKikan")
	xHikisuu	= xHikisuu & ",hidDispNaiyou=" & Request("hidDispNaiyou")
	xHikisuu	= xHikisuu & ",hidNouhinDay=" & apstrSelYMD
	xHikisuu	= xHikisuu & ",hidKubun=" & Trim(CStr(Request("hidKubun")))
	xHikisuu	= xHikisuu & ",hidTani=" & Trim(CStr(Request("hidTani")))
	xHikisuu	= xHikisuu & ",hidDisp=" & Trim(CStr(Request("hidDisp")))
	xHikisuu	= xHikisuu & ",hidHattyuCommentChkFlg=" & Request("hidHattyuCommentChkFlg")	
	'検索条件に戻す引数
	xHikisuu    = xHikisuu & ",nmCalender=" & Trim(CStr(Request("nmCalender")))
	xHikisuu    = xHikisuu & ",selKigyo=" & Trim(CStr(Request("selKigyo")))
	xHikisuu    = xHikisuu & ",selTenpo=" & Trim(CStr(Request("selTenpo")))
	xHikisuu    = xHikisuu & ",selBumon=" & Trim(CStr(Request("selBumon")))
	xHikisuu    = xHikisuu & ",selKamoku=" & Trim(CStr(Request("selKamoku")))
	xHikisuu    = xHikisuu & ",selShiire=" & Trim(CStr(Request("selShiire")))
	'検索実行かプレビューかの引数
	xHikisuu    = xHikisuu & ",hidMeisaiFlg=" & Trim(CStr(Request("hidMeisaiFlg")))
	xHikisuu    = xHikisuu & ",selTenpoList=" & Trim(CStr(Request("selTenpoList")))
%>
<body onload="location.href='../../common/status.asp?int_SessionID=<%=Session.SessionID%>&str_creDate=<%=apstrSysDate%>&str_exe=<%=xEXE%>&str_style=<%=xStyle%>&str_hikisuu=<%=xHikisuu%>&str_Return=<%=xReturnAsp%>'">
</body>
</html>
<%
End Sub

Function afUpdateWkData()
'************************************************************************
'*  関数名		: Function afUpdateWkData() 
'*	機能概要	: WKデータ更新
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'************************************************************************
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
	afUpdateWkData = False
	
On Error Resume Next
	
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 7, 11, 13, 14, 15, 16
			'企業名のみ表示の場合
			xSql = ""
			xSql = xSql & "UPDATE SVH_入荷予定一覧"
			xSql = xSql & "   SET 企業CDL   = SVH_入荷予定一覧.企業CD"
			xSql = xSql & "     , 企業名称L = M_企業.企業略称"
			xSql = xSql & "  FROM SVH_入荷予定一覧"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業"
			xSql = xSql & "    ON SVH_入荷予定一覧.企業CD = M_企業.企業CD"
			xSql = xSql & " WHERE SVH_入荷予定一覧.SESSIONID    = '" & Session.SessionID & "'" 
			xSql = xSql & "   AND SVH_入荷予定一覧.作成日時     = '" & apstrSysDate & "'"
			xSql = xSql & "   AND SVH_入荷予定一覧.帳票出力ﾌﾗｸﾞ = 1"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
				Call csOutputLogTxt(err.number, "afUpdateWkData(crw_smartphone.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Call cfCloseDatabase
				Exit Function
			End If
			
			
		Case Else
			'★ その他の場合 ★
			
			'帳票表示設定を取得
			If Not cfGetRptDispConf(Session("wk_ComCd"), Session("wk_BrcCd"), Session("wk_ComType"), "SVH_入荷予定一覧", "企業CD", "店舗CD" _
								, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
								, xstrItemTenpoNM, False) Then
				'エラー
				Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
				Call cfCloseDatabase
				Exit Function
			End If
	
			'各種名称を更新
			xSql = ""
			xSql = xSql & "UPDATE SVH_入荷予定一覧"
			xSql = xSql & "   SET 店舗名称  = " & xstrItemTenpoNM
			xSql = xSql & "     , 企業CDL   = " & xstrItemKigyoCD_L
			xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
			xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
			xSql = xSql & "  FROM SVH_入荷予定一覧"
			xSql = xSql & xstrJoinSql
			xSql = xSql & " WHERE SVH_入荷予定一覧.SESSIONID    = '" & Session.SessionID & "'" 
			xSql = xSql & "   AND SVH_入荷予定一覧.作成日時     = '" & apstrSysDate & "'"
			xSql = xSql & "   AND SVH_入荷予定一覧.帳票出力ﾌﾗｸﾞ = 1"
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
				Call csOutputLogTxt(err.number, "afUpdateWkData(crw_smartphone.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Call cfCloseDatabase
				Exit Function
			End If
	
	End Select
	
	'正常終了
	afUpdateWkData = True
	
End Function

Function afGetLblNouhinbiDate(ByVal vKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: ByVal vKigyoCd      :企業CD(IN)
'*				: ByRef rValue        :納品日ラベル(OUT)
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
Dim xTemp
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xStr = ""
	xStr = xStr & "SELECT 置換ﾗﾍﾞﾙ"
	xStr = xStr & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xStr = xStr & " WHERE 企業区分=3"
	xStr = xStr & "   AND 企業CD=" & vKigyoCd
	xStr = xStr & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xStr, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(crw.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			rValue = "納品日"
		Case SQL_SUCCESS
			rValue = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Function afOpneRpt()
'************************************************************************
'*	関数名		: Function afOpneRpt()
'*	機能概要	: レポート表示
'*	引数		: 無し
'*	戻り値		: True:成功 / False:失敗
'*	備考		:
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン

	afOpneRpt = False

	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
	'★Tablet★
		'**** 帳票を明細表示 ************
		If Cstr(Trim(Request("hidMeisaiFlg"))) = "1" Then
			'店舗SelectBoxﾃﾞｰﾀを取得
			If Not afGetTenpoSelectData() Then Exit Function
		End If
	End If


	xSql = ""
	xSql = xSql & "SELECT *"
	For xIdx = 1 To CInt(Trim(CStr(Request("selKikan"))))
		xSql = xSql & ",'" & Format(DateAdd("d",(xIdx-1),CDate(Trim(CStr(Request("hidNouhinDay"))))),"yyyy/mm/dd") & "' AS 納品日" & xIdx
	Next
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0, 1, 2, 3
			xSql = xSql & ", Right('00000000' + Convert(Varchar, 企業CD), 8) + Right('00000' + Convert(Varchar, 店舗CD), 5) + Right('0000' + Convert(Varchar, 部門CD), 4) + Right('0000' + Convert(Varchar, 科目CD), 4)"
		Case 4, 5, 6
			xSql = xSql & ", Right('00000000' + Convert(Varchar, 企業CD), 8) + Right('00000' + Convert(Varchar, 店舗CD), 5) + Right('0000' + Convert(Varchar, 部門CD), 4)"
		Case 8, 9, 10, 12
			xSql = xSql & ", Right('00000000' + Convert(Varchar, 企業CD), 8) + Right('00000' + Convert(Varchar, 店舗CD), 5)"
		Case 7, 11, 13, 14, 15, 16, 17
			xSql = xSql & ", Right('00000000' + Convert(Varchar, 企業CD), 8)"
	End Select
	xSql = xSql & " AS 改ページキー"	
	xSql = xSql & "  FROM SVH_入荷予定一覧"
	xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'" 
	xSql = xSql & "   AND 作成日時     = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 帳票出力ﾌﾗｸﾞ = 1"
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
	'★Tablet★
		'**** 帳票を明細表示 ************
		If Cstr(Trim(Request("hidMeisaiFlg"))) = "1" And Cstr(aplngSelTenpoList) <> "" Then
			Select Case Cstr(SESSION("PROCID"))
				Case P_CON_HONBU
					xSql = xSql & "   AND 店舗CD = " & aplngSelTenpoList
				Case Else
'					if Cstr(SESSION("PROCID")) = P_CON_SEE or Cstr(SESSION("PROCID")) = P_CON_SER then
'						xSql = xSql & "   AND Right('00000000' + Convert(Varchar, SVH_入荷予定一覧.企業CD), 8) + Right('00000' + Convert(Varchar, SVH_入荷予定一覧.店舗CD), 4) = '" & right(aplngSelTenpoList,12) & "'"
'					else
						xSql = xSql & "   AND Right('00000000' + Convert(Varchar, SVH_入荷予定一覧.企業CD), 8) + Right('00000' + Convert(Varchar, SVH_入荷予定一覧.店舗CD), 4) = '" & aplngSelTenpoList & "'"
'					end if
			End Select
		End If
	End If
	xSql = xSql & " ORDER BY "
	xSql = xSql & " CASE WHEN 企業CD = " & Session("wk_ComCd") & " THEN 0 ELSE 企業CD END"
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0
			xSql = xSql & ", 店舗CD, 部門CD, 科目CD, 明細キー"
		Case 1
			xSql = xSql & ", 店舗CD, 部門CD, 科目CD, ヘッダキー, 明細キー"
		Case 2
			xSql = xSql & ", 店舗CD, 部門CD, 科目CD, ヘッダキー, 大分類CD, 明細キー"
		Case 3
			xSql = xSql & ", 店舗CD, 部門CD, 科目CD, ヘッダキー, 大分類CD, 中分類CD, 明細キー"
		Case 4
			xSql = xSql & ", 店舗CD, 部門CD, ヘッダキー, 明細キー"
		Case 5
			xSql = xSql & ", 店舗CD, 部門CD, ヘッダキー, 大分類CD, 明細キー"
		Case 6
			xSql = xSql & ", 店舗CD, 部門CD, ヘッダキー, 大分類CD, 中分類CD, 明細キー"
		Case 7
			xSql = xSql & ", ヘッダキー, 明細キー"
		Case 8
			xSql = xSql & ", 店舗CD, 明細キー"
		Case 9
			xSql = xSql & ", 店舗CD, 大分類CD, 明細キー"
		Case 10
			xSql = xSql & ", 店舗CD, 大分類CD, 中分類CD, 明細キー"
		Case 11
			xSql = xSql & ", ヘッダキー, 明細キー"
		Case 12
			xSql = xSql & ", 店舗CD, 明細キー"
		Case 13
			xSql = xSql & ", 明細キー"
		Case 14
			xSql = xSql & ", 明細キー"
		Case 15
			xSql = xSql & ", 大分類CD, 明細キー"
		Case 16
			xSql = xSql & ", 大分類CD, 中分類CD, 明細キー"
	End Select

	'発注コメント表示
	If Trim(CStr(Request("hidHattyuCommentChkFlg"))) = "1" Then
		xSql = xSql & ", 出力内容フラグ , 発注コメント納品日 , 発注コメント配送パターンCD , 発注コメント当日フラグ DESC, 発注コメントID "
	end if

	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
	'★SmartPhone★
		'**** 帳票をHTML表示 ************
			'ReportData取得
			Select Case cfMkArraySearchData(xSql,xCnt,apstrReportData, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afOpneRpt(crw_smartphone.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End Select
	
			'HTML表示
			Call asMakeHtml()
			
			'操作監視履歴(検索終了)
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteEndLog(False, apstrSysDate)
			End If
	End If
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
	'★Tablet★
		'**** 帳票を明細表示 ************
		If Cstr(Trim(Request("hidMeisaiFlg"))) = "1" Then
			'ReportData取得
			Select Case cfMkArraySearchData(xSql,xCnt,apstrReportData, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afOpneRpt(crw_smartphone.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Exit Function
			End Select
			
			'明細表示
			If Cstr(apintPhase) <> "2" Then
				'全画面
				Call asMakeTabletMeisaiHtml()
			Else
				'明細のみ
				'企業名称取得
				If Not afGetKigyoName() Then Exit Function
				'HTML表示
				Call asMakeTabletMeisaiHtml_Meisai()
			End If
			
			'操作監視履歴(検索終了)
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteEndLog(False, apstrSysDate)
			End If
		Else
		'**** 帳票をPDF表示 *************
			
			'納品日ラベル取得
			If Not afGetLblNouhinbiDate(SESSION("WK_ComCD"), apstrLblNouhinbiDate) Then
				apstrLblNouhinbiDate = "納品日"
			End If
			
			'帳票エンジンのオブジェクト生成
			Set xobjSvf = New SvfAccessor
			
			
			'データ抽出SQL
			xobjSvf.pSql = xSql
			'出力形式(ページ,日付,時間)
			xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
			
			'レイアウトファイル名
			If Trim(CStr(Request("hidDispNaiyou"))) = "0" Then
				'表示内容が数量の場合、縦表示
				Select Case CInt(Trim(CStr(Request("hidOrder"))))
					Case 0, 8, 9, 10, 12, 13, 14, 15, 16
						xobjSvf.pLayoutFileName = "ghr190_1.xml"
					Case 4, 5, 6
						If Trim(CStr(Request("hidHattyuCommentChkFlg"))) = "1" Then
							xobjSvf.pLayoutFileName = "ghr190_5.xml"
						else	
							xobjSvf.pLayoutFileName = "ghr190_2.xml"
						end if
					Case Else
						xobjSvf.pLayoutFileName = "ghr190_2.xml"
				End Select
			Else
				'表示内容が金額の場合、横表示
				Select Case CInt(Trim(CStr(Request("hidOrder"))))
					Case 0, 8, 9, 10, 12, 13, 14, 15, 16
						xobjSvf.pLayoutFileName = "ghr190_3.xml"
					Case Else
						xobjSvf.pLayoutFileName = "ghr190_4.xml"
				End Select
			End If
			
			'直接設定
			xobjSvf.AddItemAssign "出力区分", Trim(CStr(Request("hidKubun")))
			If Trim(CStr(Request("hidDispNaiyou"))) = "0" Then
				xobjSvf.AddItemAssign "表示単位", Trim(CStr(Request("hidTani")))
			End If
			Select Case CInt(Trim(CStr(Request("hidOrder"))))
				Case 0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 14, 15, 16
					xobjSvf.AddItemAssign "食材CD表示", Trim(CStr(Request("hidDisp")))
				Case Else
					xobjSvf.AddItemAssign "食材CD表示", Trim(CStr(Request("hidDisp")))
			End Select
			Select Case CInt(Trim(CStr(Request("hidOrder"))))
				Case 0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 14, 15, 16
					xobjSvf.AddItemAssign "明細区分", "食材"
				Case 7, 11
					xobjSvf.AddItemAssign "明細区分", "店舗"
				Case 12, 13
					xobjSvf.AddItemAssign "明細区分", "仕入先"
			End Select
			Select Case CInt(Trim(CStr(Request("hidOrder"))))
				Case 1, 2, 3, 4, 5, 6, 11
					xobjSvf.AddItemAssign "ヘッダ区分", "仕入先"
				Case 7
					xobjSvf.AddItemAssign "ヘッダ区分", "食材"
			End Select
			xobjSvf.AddItemAssign "Text納品日", apstrLblNouhinbiDate
			
			'帳票出力処理実行
			fName = xobjSvf.Execute()
			bRunSuccess = (fName <> "")
			iWhichRpt = CInt(Request.QueryString("cboReport"))
			
			'オブジェクトの破棄
			Set xobjSvf = Nothing

			'操作監視履歴(検索終了)
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteEndLog(true, apstrSysDate)
			End If

			'帳票表示HTMLの生成
			If bRunSuccess Then
''				Call csMakePdf_iPad("pdf_close.asp",80,fName,Trim(CStr(Request("hidDispNaiyou"))),"A4","入荷予定/発注実績一覧プレビュー")
				Call csShowPdf(fName, "入荷予定/発注実績一覧プレビュー", Trim(CStr(Request("hidDispNaiyou"))), "A4")
			Else
				'SVFServerError
				Call asDisplayMsg(999)
			End If
			Call CloseAndCleanup()
			
		End If
	End If


	afOpneRpt = True
	
End Function

Function afGetTenpoSelectData()
'************************************************************************
'*	関数名		: Function afGetTenpoSelectData()
'*	機能概要	: 店舗SelectBoxﾃﾞｰﾀを取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetTenpoSelectData = False


	'◆◆店舗Selectデータが必要かどうか◆◆◆◆◆◆
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0,1,2,3,4,5,6,8,9,10,12
		Case Else
			'必要なし
			aplngTenpoSelectCnt = 0
			afGetTenpoSelectData = True
			Exit Function
	End Select
	If CStr(Session("wk_ComType")) = CON_TENPO Then
		'店舗ログイン時は必要なし
		aplngTenpoSelectCnt = 0
		afGetTenpoSelectData = True
		Exit Function
	End If


	xSql = xSql & "SELECT DISTINCT"
	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_HONBU
			xSql = xSql & "   SVH_入荷予定一覧.店舗CD"
		Case Else
			xSql = xSql & "   Right('00000000' + Convert(Varchar, SVH_入荷予定一覧.企業CD), 8) + Right('00000' + Convert(Varchar, SVH_入荷予定一覧.店舗CD), 4)"
	End Select
	xSql = xSql & " , SVH_入荷予定一覧.店舗名称"
	xSql = xSql & " , M_企業.企業略称"
	xSql = xSql & " , CASE WHEN SVH_入荷予定一覧.企業CD = " & Session("wk_ComCd") & " THEN 0 ELSE SVH_入荷予定一覧.企業CD END"
	xSql = xSql & "  FROM SVH_入荷予定一覧"
	xSql = xSql & "  LEFT JOIN M_企業"
	xSql = xSql & "    ON SVH_入荷予定一覧.企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'" 
	xSql = xSql & "   AND 作成日時     = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 帳票出力ﾌﾗｸﾞ = 1"
	xSql = xSql & " ORDER BY "
	xSql = xSql & " CASE WHEN SVH_入荷予定一覧.企業CD = " & Session("wk_ComCd") & " THEN 0 ELSE SVH_入荷予定一覧.企業CD END"
	Select Case cfMkArraySearchData(xSql,aplngTenpoSelectCnt,apstrTenpoSelect, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoSelectData(crw_smartphone.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Exit Function
	End Select

	If Trim(CStr(Request("selTenpoList"))) = "" Or Trim(CStr(Request("selTenpoList"))) = "0" Or Trim(CStr(Request("selTenpoList"))) = "NOSELECT" Then
		aplngSelTenpoList = apstrTenpoSelect(0,0)
		aplngSelTenpoIdx  = 0
	Else
		aplngSelTenpoList = Trim(CStr(Request("selTenpoList")))
		aplngSelTenpoIdx  = 0
	End If

	afGetTenpoSelectData = True

End Function

Function afGetKigyoName()
'************************************************************************
'*	関数名		: Function afGetKigyoName()
'*	機能概要	: 企業名称を取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetKigyoName = False


	'◆◆企業名称データが必要かどうか◆◆◆◆◆◆
	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_HONBU,P_CON_SVR
			'必要なし
			apstrKigyoName = ""
			afGetKigyoName = True
			Exit Function
	End Select

	If Cstr(aplngSelTenpoList) <> "" Then
		xSql = xSql & "SELECT M_企業.企業略称"
		xSql = xSql & "  FROM M_企業"
		xSql = xSql & "  LEFT JOIN M_店舗"
		xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
		xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, M_企業.企業CD), 8) + Right('00000' + Convert(Varchar, M_店舗.店舗CD), 4) = '" & aplngSelTenpoList & "'"
		Select Case cfMkArraySearchData(xSql,xCnt,xData, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKigyoName(crw_smartphone.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		End Select
		apstrKigyoName = xData(0,0)
	Else
		apstrKigyoName = ""
	End If

	afGetKigyoName = True

End Function

Sub asMakeHtml()
'************************************************************************
'*	関数名		: Sub asMakeHtml()
'*	機能概要	: HTML表示
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
<title>入荷予定/発注実績一覧プレビュー</title>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<link rel="StyleSheet" type="text/css" href="ghr190.css">
<script type="text/javascript" src="<% = JQUERY_JS_PATH %>"></script>
<script type="text/javascript" src="<% = TABLET_JS_PATH %>"></script>
<%
	Call csHTMLiScrollScript(86, 0)
%>
<script type="text/javascript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "入荷予定一覧" %>
	return true;
}

var openedIndex = ""
function disabledSwitch(vIdx)
{
	// 既に開いている食材詳細を閉じる	
    if ((openedIndex != "") && (openedIndex != vIdx)) {
         disabledSwitch(openedIndex);
    }

    if ($("#divFoodMeisai_" + vIdx).css("display") == "none")
    {
        $("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(0deg)");
        $("#divFoodMeisai_" + vIdx).css("display", "block");
        openedIndex = vIdx;
    }
    else
    {
        $("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(-90deg)");
        $("#divFoodMeisai_" + vIdx).css("display", "none");
        openedIndex = "";
    }
}
function disabledHattyuCommentSwitch(vIdx)
{
	// 既に開いている食材詳細を閉じる	
    if ((openedIndex != "") && (openedIndex != vIdx)) {
         disabledHattyuCommentSwitch(openedIndex);
    }

    if ($("#divHattyuCommentMeisai_" + vIdx).css("display") == "none")
    {
        $("#fontHattyuCommentYajirushi_" + vIdx).css("-webkit-transform", "rotate(0deg)");
        $("#divHattyuCommentMeisai_" + vIdx).css("display", "block");
        openedIndex = vIdx;
    }
    else
    {
        $("#fontHattyuCommentYajirushi_" + vIdx).css("-webkit-transform", "rotate(-90deg)");
        $("#divHattyuCommentMeisai_" + vIdx).css("display", "none");
        openedIndex = "";
    }
}
-->
</script>

</head>
<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
<%'戻るボタン押下%>
<form action="list_iphone.asp" method="post" name="frmBack" target="_self" onsubmit="return false;">
	<input type="hidden" name="nmCalender"	value="<%=Request("nmCalender")%>">	<!--基点日-->
	<input type="hidden" name="selKigyo"	value="<%=Request("selKigyo")%>">	<!--企業CD-->
	<input type="hidden" name="selTenpo"	value="<%=Request("selTenpo")%>">	<!--店舗CD-->
	<input type="hidden" name="selBumon"	value="<%=Request("selBumon")%>">	<!--部門CD-->
	<input type="hidden" name="selKamoku"	value="<%=Request("selKamoku")%>">	<!--科目CD-->
	<input type="hidden" name="selShiire"	value="<%=Request("selShiire")%>">	<!--仕入先CD-->
</form>

<div id="header">
	<%Call asMakeHtml_Header()%>
</div>

<div id="wrapper">
    <div id="scroller">
		<%Call asMakeHtml_Meisai()%>
    </div>
</div>

<div id="footer">
</div>

</body>
</html>
<%
End Sub

Sub asMakeHtml_Header()
'************************************************************************
'*	関数名		: Sub asMakeHtml_Header()
'*	機能概要	: HTML表示(ﾍｯﾀﾞｰ部)
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xDateWidth		'日付幅
Dim xNouhinDate()	'日付ﾃﾞｰﾀ

	'納品日の再セット
	xDateWidth = 100/(CInt(Trim(CStr(Request("selKikan"))))+1)
	Redim xNouhinDate(2,CInt(Trim(CStr(Request("selKikan"))))-1)
	For xIdx = 1 To CInt(Trim(CStr(Request("selKikan"))))
		xNouhinDate(2,xIdx-1) = ""
		If xIdx = 1 Then
			'最初の列
			xNouhinDate(0,xIdx-1) = Cint(Mid(apstrReportData(P_CON_NOUHINBI_1,0),6,2)) & "/" & Cint(Right(apstrReportData(P_CON_NOUHINBI_1,0),2))
			xNouhinDate(1,xIdx-1) = "(" & WeekDayName(Weekday(apstrReportData(P_CON_NOUHINBI_1,0)),True) & ")"
		Else
			If Cint(Right(apstrReportData(P_CON_NOUHINBI_1 + xIdx - 1,0),2)) = 1 Then
			'月初め はm/d表示
				xNouhinDate(0,xIdx-1) = Cint(Mid(apstrReportData(P_CON_NOUHINBI_1 + xIdx - 1,0),6,2)) & "/" & Cint(Right(apstrReportData(P_CON_NOUHINBI_1 + xIdx - 1,0),2))
				xNouhinDate(1,xIdx-1) = "(" & WeekDayName(Weekday(apstrReportData(P_CON_NOUHINBI_1 + xIdx - 1,0)),True) & ")"
			Else
				xNouhinDate(0,xIdx-1) = Cint(Right(apstrReportData(P_CON_NOUHINBI_1 + xIdx - 1,0),2))
				xNouhinDate(1,xIdx-1) = "(" & WeekDayName(Weekday(apstrReportData(P_CON_NOUHINBI_1 + xIdx - 1,0)),True) & ")"
			End If
		End If
		'文字色の設定
		If xNouhinDate(1,xIdx-1) = "(土)" Then
			xNouhinDate(1,xIdx-1) = Replace(xNouhinDate(1,xIdx-1),"土","<font class='ColorSaturday'>土</font>")
		End If
		If xNouhinDate(1,xIdx-1) = "(日)" Then
			xNouhinDate(1,xIdx-1) = Replace(xNouhinDate(1,xIdx-1),"日","<font class='ColorSunday'>日</font>")
		End If
	Next
%>
    <table height="85px" width="100%" valign="middle">
    <tr style="height:40px;">
		<td align="left">
		<table>
			<tr>
				<td>
					<div id="divCloseBtn" style="; width:58px; height:36px; position:relative; top:0px; left:0px;">
						<canvas id="cvsTopBtn" width="80px" height="36px"></canvas>
						<font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
						<script>
						<!--
						cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
						cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
						-->
						</script>
					</div>
				</td>
				<td>
					<div id="divCloseBtn2" style=";width:70px; height:36px; position:relative; top:0px; left:0px;">
						<canvas id="cvsMenuBtn" width="85px" height="36px"></canvas>
						<font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
						<script>
						<!--
						cfArrowBoxFill("cvsMenuBtn", 90, 36, 9, 4, "left");
						cfArrowBoxStroke("cvsMenuBtn", 90, 36, 9, 4, "left", "black");
						-->
						</script>
					</div>
				</td>
				<td>
				    <div id="divBackBtn" style="width:63px; height:36px; position:relative; top:0px; left:0px;">
				        <canvas id="cvsBackBtn" width="63px" height="36px"></canvas>
				        <font class="arrowBtn" onclick="frmBack.submit();">戻　る</font>
				        <script>
				        <!--
				        cfArrowBoxFill("cvsBackBtn", 63, 36, 9, 4, "left");
				        cfArrowBoxStroke("cvsBackBtn", 63, 36, 9, 4, "left", "black");
				        -->
				        </script>
				    </div>
				</td>
			</tr>
		</table>
		</td>
        <td align="right">
        <%If Cstr(Trim(Request("hidDispNaiyou"))) = "0" Then%>
            <font color="white">数量表示</font>
        <%Else%>
			<font color="white">金額表示</font>
        <%End If%>
        </td>
    </tr>
    <tr style="height:45px;">
		<td width="100%" align="center" colspan="2">
		<table width="100%" align="center" class="tbl_radius tbl_border">
			<tr>
			<%For xIdx = 0 To Ubound(xNouhinDate,2)%>
				<td width="<%=xDateWidth%>%" align="center" valign="middle"
				 class="week_header weekdate cell_field2"><%=xNouhinDate(0,xIdx)%><br><%=xNouhinDate(1,xIdx)%></td>
			<%Next%>
				<td width="<%=xDateWidth%>%" align="center" valign="middle"
				 class="week_sum weekdate" nowrap>合計</td>
			</tr>
		</table>
		</td>
    </tr>
    </table>
<%
End Sub

Sub asMakeHtml_Meisai()
'************************************************************************
'*	関数名		: Sub asMakeHtml_Meisai()
'*	機能概要	: HTML表示(明細部)
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'*	         	: Rev 12.8.24 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xIdx
Dim xIndex
Dim xCnt
Dim xPageKey		'前回の改ページキー
Dim xHeaderTitle	'ﾍｯﾀﾞｰﾀｲﾄﾙ
Dim xHeaderKey		'ﾍｯﾀﾞｰｷｰ
Dim xMeisaiTitle	'明細ﾀｲﾄﾙ
Dim xMeisaiSum		'合計数
Dim xPAGE_KEY		'改ページキー
Dim xKiryouR		'企業(R)or(E)名称
Dim xKigyoTitle		'企業名称ﾀｲﾄﾙ
Dim xDateWidth		'日付幅	  
Dim xZenHattyuCommentNouhinBi
Dim xHattyuCommentHtmlTojiSyutyuryokuFlg	'発注コメントHTML表示部しめ部分表示 0:未 1:済
Dim xHattyuCommentDisp	'発注コメント表示用 (改行処理後)


	'ﾍｯﾀﾞｰﾀｲﾄﾙの決定
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 4,11
			xHeaderTitle = "仕入先名"
		Case 7
			xHeaderTitle = "食材名"
		Case Else
			xHeaderTitle = ""
	End Select

	'明細ﾀｲﾄﾙの決定
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0,4,8,14
			xMeisaiTitle = "食材名"
		Case 7,11
			xMeisaiTitle = "店舗名"
		Case 13
			xMeisaiTitle = "仕入先名"
	End Select

	'日付幅
	xDateWidth = 100/(CInt(Trim(CStr(Request("selKikan"))))+1)
	
	'初期化
	xPAGE_KEY   = P_CON_NOUHINBI_1 + CInt(Trim(CStr(Request("selKikan"))))
	xCnt		= 1
	xPageKey	= 0
	xHeaderKey	= 0
%>
	<table width="100%" align="center" cellpadding="3">
	<tr><td style="font-size:3px;">&nbsp;</td></tr>
	
<%For xIdx = 0 To Ubound(apstrReportData,2)%>
	<%If apstrReportData(xPAGE_KEY,xIdx) <> xPageKey Or apstrReportData(P_CON_HEADDER_KEY,xIdx) <> xHeaderKey Then%>
		<%If xIdx <> 0 Then%>
			<%'発注コメント表示時で最後の行が明細データがなく発注コメントだった場合のレイアウト調整%>
			<%if xHattyuCommentHtmlTojiSyutyuryokuFlg = 0 and apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx -1) = "0" then		  %>
				<!--発注コメント表示締め部-->
									</table>
								</div>
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<%end if%>		
		
		</table>
		</td>
	</tr>
	<tr><td>&nbsp;</td></tr>
		<%End If%>
	<tr>
		<td>
		<table align="center" width="100%" class="tbl_radius tbl_shadow tbl_border">
		<%If CInt(Trim(CStr(Request("hidOrder")))) <> 13 And CInt(Trim(CStr(Request("hidOrder")))) <> 14 Then%>
		<!--企業・店舗情報-->
		<tr class="TrTopInfo">
			<td colspan="<%=CInt(Trim(CStr(Request("selKikan"))))+1%>">

			<%'**** 通常ヘッダ ↓↓***********************************************
			If xHeaderTitle <> "食材名" Then%>
			<table width="100%" border="0" class="fontSmall">
			<tr>
				<td align="left" valign="top" width="58px" nowrap>企業名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_KIGYOCD_L,xIdx)%>&nbsp;&nbsp;<%=apstrReportData(P_CON_KIGYONAME_L,xIdx)%></td>
			</tr>
			<%If apstrReportData(P_CON_KIGYONAME_R,xIdx) <> "" And IsNull(apstrReportData(P_CON_KIGYONAME_R,xIdx)) = False Then
				xKiryouR = Replace(apstrReportData(P_CON_KIGYONAME_R,xIdx),"企業(R)","")
				xKiryouR = Replace(xKiryouR,"企業(E)","")
				xKiryouR = Replace(xKiryouR,":","")
				xKiryouR = Trim(xKiryouR)
				If InStr(1,apstrReportData(P_CON_KIGYONAME_R,xIdx),"企業(R)") > 0 Then
					'ｼﾞｰ
					xKigyoTitle = "企業名(R)"
				Else
					'ｻﾞｰ
					xKigyoTitle = "企業名(E)"
				End If%>
			<tr>
				<td align="left" valign="top" width="58px" nowrap><%=xKigyoTitle%></td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=xKiryouR%></td>
			</tr>
			<%End If%>
			<%If Cint(apstrReportData(P_CON_TENPOCD,xIdx)) <> 0 Then%>
			<tr>
				<td align="left" valign="top" width="58px" nowrap>店舗名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_TENPOCD,xIdx)%>&nbsp;&nbsp;<%=apstrReportData(P_CON_TENPONAME,xIdx)%></td>
			</tr>
			<%End If%>
			
			<%If Cint(apstrReportData(P_CON_BUMONCD,xIdx)) <> 0 Then%>
			<tr>
				<td align="left" valign="top" width="58px" nowrap>部門名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_BUMONCD,xIdx)%>&nbsp;&nbsp;<%=apstrReportData(P_CON_BUMONNAME,xIdx)%></td>
			</tr>
			<%End If%>
			
			<%If Cint(apstrReportData(P_CON_KAMOKUCD,xIdx)) <> 0 Then%>
			<tr>
				<td align="left" valign="top" width="58px" nowrap>科目名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_KAMOKUCD,xIdx)%>&nbsp;&nbsp;<%=apstrReportData(P_CON_KAMOKUNAME,xIdx)%></td>
			</tr>
			<%End If%>
			
			<%If xHeaderTitle <> "" Then%>
			<tr>
				<td align="left" valign="top" width="58px" nowrap><%=xHeaderTitle%></td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_HEADDER_NAME,xIdx)%></td>
			</tr>
			<%End If%>
			</table>
			<%'**** 通常ヘッダ ↑↑************************************************
		Else
			  '**** 食材ヘッダ ↓↓************************************************%>
			<table width="100%" border="0" class="fontSmall">
			<tr>
				<td width="35px" align="center" rowspan="2">
					<button class="disabledSwitchBtn" onclick="disabledSwitch(<%=xCnt%>);" id="btnYajirushi_<%=xCnt%>" name="btnYajirushi_<%=xCnt%>">
						<font id="fontYajirushi_<%=xCnt%>" class="disabledSwitchFont">▼</font>
					</button>
				</td>
				<td align="left" valign="top" width="45px" nowrap>企業名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_KIGYOCD_L,xIdx)%>&nbsp;&nbsp;<%=apstrReportData(P_CON_KIGYONAME_L,xIdx)%></td>
			</tr>
			<tr>
				<td align="left" valign="top" width="45px" nowrap>食材名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_HEADDER_NAME,xIdx)%></td>
			</tr>
			<tr>
				<td colspan="4">
				<div id="divFoodMeisai_<%=xCnt%>" style="display:none;">
					<table align="center" width="90%" border="0" cellspacing="0" cellpadding="0" class="fontSmall">
					<tr>
						<td colspan="4"><hr size="1"></td>
					</tr>
					<tr>
						<td align="left" width="20%" nowrap>食材CD</td>
						<td align="left" colspan="3">：<%=apstrReportData(P_CON_HEADDER_CD,xIdx)%></td>
					</tr>
					<%If IsNull(apstrReportData(P_CON_HACCHU_TANNI,xIdx)) = False Then
						If Cstr(Trim(apstrReportData(P_CON_HACCHU_TANNI,xIdx))) <> "" Then%>
					<tr>
						<td align="left" width="20%" nowrap>発注単位</td>
						<td align="left" width="30%">：<%=apstrReportData(P_CON_HACCHU_TANNI,xIdx)%></td>
						<%End If
					End If%>
					<%If IsNull(apstrReportData(P_CON_TANKA_TANNI,xIdx)) = False Then
						If Cstr(Trim(apstrReportData(P_CON_TANKA_TANNI,xIdx))) <> "" Then%>
						<td align="left" width="20%" nowrap>単価単位</td>
						<td align="left" width="30%">：<%=apstrReportData(P_CON_TANKA_TANNI,xIdx)%></td>
					</tr>
						<%End If
					End If%>
					</table>
				</div>
				</td>
			</tr>
			</table>
			<%'**** 食材ヘッダ ↑↑************************************************
			End If%>
			</td>
		</tr>
		<%End If%>
	<%End If%>
	
	<%'発注コメント表示内容加工%>
	<%if apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx) = "0" then	
		If apstrReportData(xPAGE_KEY,xIdx) <> xPageKey Or apstrReportData(P_CON_HEADDER_KEY,xIdx) <> xHeaderKey Then
			xZenHattyuCommentNouhinBi = ""
		%>
		<!--発注コメントヘッダー部-->
		<tr class="TrHattyuCommentTitle">
			<td colspan="<%=CInt(Trim(CStr(Request("selKikan"))))+1%>">
				
				
				<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr style="height:26px;">
						<td width="35px" align="center">
							<button class="disabledSwitchBtn" onclick="disabledHattyuCommentSwitch(<%=xCnt%>);" id="btnHattyuCommentYajirushi_<%=xCnt%>" name="btnHattyuCommentYajirushi_<%=xCnt%>">
								<font id="fontHattyuCommentYajirushi_<%=xCnt%>" class="disabledHattyuCommentSwitchFont">▼</font>
							</button>
						</td>
						<td align="left">
							<table onclick="disabledHattyuCommentSwitch(<%=xCnt%>);" class="fontSmall">
							<tr>
								<td align="left" valign="top" width="*">
									<font class="FontLarge">&nbsp;&nbsp;発注コメント</font>
								</td>
							</tr>
							</table>
						</td>
					</tr>
					<tr class="TrHattyuCommentMeisai">
						<td colspan="2">
							<div id="divHattyuCommentMeisai_<%=xCnt%>" style="display:none;">
								<table align="center" width="90%" border="0" cellspacing="0" cellpadding="0" class="fontSmall">
								<tr>
									<td colspan="3"><hr size="1"></td>
								</tr>
		<%
			xHattyuCommentHtmlTojiSyutyuryokuFlg = 0
		end if
		%>
		<!--発注コメント明細部-->
								<tr>
									<td width="70px" align="left" valign="top">
										<%if apstrReportData(P_CON_HC_NOUHINBI,xIdx) = xZenHattyuCommentNouhinBi then%>
											&nbsp;
										<%else%>
											&nbsp;<%=apstrReportData(P_CON_HC_NOUHINBI,xIdx)%>
										<%end if%>
									</td>
									<td width="5px" align="left" valign="top">
										：
									</td>
									<%									
								'発注コメント加工
									xHattyuCommentDisp = Replace(apstrReportData(P_CON_HC,xIdx), vbCrLf, "<br>")
									if xHattyuCommentDisp = apstrReportData(P_CON_HC,xIdx) then
										xHattyuCommentDisp = Replace(apstrReportData(P_CON_HC,xIdx), vbCr, "<br>")
									end if
									if xHattyuCommentDisp = apstrReportData(P_CON_HC,xIdx) then
										xHattyuCommentDisp = Replace(apstrReportData(P_CON_HC,xIdx), vbLf, "<br>")
									end if
									%>
									<td width="*" align="left" valign="top"><%=xHattyuCommentDisp%></td>
								</tr>
		<%
			xZenHattyuCommentNouhinBi = apstrReportData(P_CON_HC_NOUHINBI,xIdx)
	  end if%>	

	<%if apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx) = "1" then		  %>
		<%if apstrReportData(P_CON_HC_DISPFLG,xIdx) = "1" and xHattyuCommentHtmlTojiSyutyuryokuFlg = 0 then		  %>
			<!--発注コメント表示締め部-->
								</table>
							</div>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<%
			xHattyuCommentHtmlTojiSyutyuryokuFlg = 1
		 end if%>
		
		<!--明細-->
		<tr class="TrTitle">
			<td colspan="<%=CInt(Trim(CStr(Request("selKikan"))))+1%>">
			
		<%'==== 明細が食材CD ↓↓==================================================
		If xMeisaiTitle = "食材名" Then%>
			<table width="100%" class="tbl_radius foodname" border="0" cellspacing="0" cellpadding="0">
			<tr style="height:26px;">
			<%If apstrReportData(P_CON_MEISAI_NAME,xIdx) = "合計" Then%>
				<td align="center">
					<font class="FontLarge"><%=apstrReportData(P_CON_MEISAI_NAME,xIdx)%></font>
				</td>
			<%Else%>
				<td width="35px" align="center">
					<button class="disabledSwitchBtn" onclick="disabledSwitch(<%=xCnt%>);" id="btnYajirushi_<%=xCnt%>" name="btnYajirushi_<%=xCnt%>">
						<font id="fontYajirushi_<%=xCnt%>" class="disabledSwitchFont">▼</font>
					</button>
				</td>
				<td align="left">
					<table onclick="disabledSwitch(<%=xCnt%>);" class="fontSmall">
					<tr>
						<td align="left" valign="top" width="50px">
							<font class="FontLarge">&nbsp;&nbsp;食材名</font>
						</td>
						<td align="left" valign="top" width="10px">
							<font class="FontLarge">：</font>
						</td>
						<td align="left" valign="top" width="*">
							<font class="FontLarge"><%=apstrReportData(P_CON_MEISAI_NAME,xIdx)%>
						</td>
					</tr>
					</table>
				</td>
			</tr>
			<tr>
				<td colspan="2">
				<div id="divFoodMeisai_<%=xCnt%>" style="display:none;">
					<table align="center" width="90%" border="0" cellspacing="0" cellpadding="0" class="fontSmall">
					<tr>
						<td colspan="4"><hr size="1"></td>
					</tr>
					<tr>
						<td align="left" width="25%" nowrap>食材CD</td>
						<td align="left" colspan="3">：<%=apstrReportData(P_CON_MEISAI_CD,xIdx)%></td>
					</tr>
					<%If IsNull(apstrReportData(P_CON_HACCHU_TANNI,xIdx)) = False Then
						If Cstr(Trim(apstrReportData(P_CON_HACCHU_TANNI,xIdx))) <> "" Then%>
					<tr>
						<td align="left" width="25%" nowrap>発注単位</td>
						<td align="left" width="25%">：<%=apstrReportData(P_CON_HACCHU_TANNI,xIdx)%></td>
						<%End If
					End If%>
					<%If IsNull(apstrReportData(P_CON_TANKA_TANNI,xIdx)) = False Then
						If Cstr(Trim(apstrReportData(P_CON_TANKA_TANNI,xIdx))) <> "" Then%>
						<td align="left" width="25%" nowrap>単価単位</td>
						<td align="left" width="25%">：<%=apstrReportData(P_CON_TANKA_TANNI,xIdx)%></td>
					</tr>
						<%End If
					End If%>
					</table>
				</div>
				</td>
			<%End If%>
			</tr>
			</table>	  
		<%'==== 明細が食材CD ↑↑==================================================
		Else
		  '==== 明細が店舗CD,仕入先CD ↓↓=========================================%>
			<table width="100%" class="tbl_radius foodname fontSmall" border="0" cellspacing="0" cellpadding="0">
			<tr style="height:26px;">
			<%If apstrReportData(P_CON_MEISAI_NAME,xIdx) = "合計" Then%>
				<td align="left"><%=apstrReportData(P_CON_MEISAI_NAME,xIdx)%></td>
			<%Else%>
				<td align="left" width="55px" nowrap><%=xMeisaiTitle%></td>
				<td align="left">：<%=apstrReportData(P_CON_MEISAI_NAME,xIdx)%></td>
			<%End If%>
			</tr>
			</table>
		<%'==== 明細が店舗CD,仕入先CD ↑↑=========================================
		End If%>
			</td>
		</tr>
		<tr class="TrMeisai">
		<%xMeisaiSum = 0%>
		<%
		For xIndex = 0 To CInt(Trim(CStr(Request("selKikan"))))-1
			'*** 納品1～7までを表示 ***
			If Cstr(Trim(Request("hidDispNaiyou"))) = "0" Then%>
				<td width="<%=xDateWidth%>%" align="right" class="weekheight weekdate cell_field2"><%=apstrReportData(P_CON_NOUHIN_1 + xIndex,xIdx)%></td>
			<%Else%>
				<td width="<%=xDateWidth%>%" align="right" class="weekheight weekdate cell_field2"><%=FormatNumber(apstrReportData(P_CON_NOUHIN_1 + xIndex,xIdx),False,False,False,True)%></td>
			<%End If%>
			
			<%'*** 合計金額の計算 ***
			If IsNull(apstrReportData(P_CON_NOUHIN_1 + xIndex,xIdx)) = False Then
				xMeisaiSum = xMeisaiSum + Ccur(apstrReportData(P_CON_NOUHIN_1 + xIndex,xIdx))
			End If%>
		<%Next%>
			<%If Cstr(Trim(Request("hidDispNaiyou"))) = "0" Then%>
				<td width="<%=xDateWidth%>%" class="MeisaiSum weekheight weekdate" align="right" class="weekheight weekdate"><%=xMeisaiSum%></td>
			<%Else%>
				<td width="<%=xDateWidth%>%" class="MeisaiSum weekheight weekdate" align="right" class="weekheight weekdate"><%=FormatNumber(xMeisaiSum,False,False,False,True)%></td>
			<%End If%>
		</tr>
	<%end if%>
	<%xPageKey = apstrReportData(xPAGE_KEY,xIdx)
	  xHeaderKey = apstrReportData(P_CON_HEADDER_KEY,xIdx)
	  xCnt = xCnt + 1%>
<%Next%>

<%'発注コメント表示時で最後の行が明細データがなく発注コメントだった場合のレイアウト調整%>
<%if apstrReportData(P_CON_HC_DISPFLG,Ubound(apstrReportData,2)) = "1" and xHattyuCommentHtmlTojiSyutyuryokuFlg = 0 _
	and apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,Ubound(apstrReportData,2)) = "0" then		  %>
	<!--発注コメント表示締め部-->
						</table>
					</div>
				</td>
			</tr>
		</table>
	</td>
</tr>
<%end if%>

		</table>
		</td>
	</tr>
	<tr><td>&nbsp;</td></tr>
	</table>

	<!-- 全体表示用の余白 -->
	<table align="center" border="0" cellspacing="0" cellpadding="0" style="width:95%;">
	<tr height="200px">
		<td>&nbsp;</td>
	</tr>
	</table>
<%
End Sub


Sub asMakeTabletMeisaiHtml()
'************************************************************************
'*	関数名		: Sub asMakeTabletMeisaiHtml()
'*	機能概要	: Tablet 明細表示
'*	引数		: 無し
'*	備考		: 
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'************************************************************************
Dim xHeaderHeight	'ﾍｯﾀﾞｰの高さ

	Select Case Cstr(SESSION("PROCID"))
		Case P_CON_SEE,P_CON_SER
			'ﾍｯﾀﾞｰに企業・店舗有り
			xHeaderHeight = 180
		Case Else
			'ﾍｯﾀﾞｰに店舗有り
			xHeaderHeight = 160
	End Select
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 7,11,13,14,15,16
			'ﾍｯﾀﾞｰのみ
			xHeaderHeight = 85
	End Select
	If CStr(Session("wk_ComType")) = CON_TENPO Then
		'ﾍｯﾀﾞｰのみ
		xHeaderHeight = 85
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
<title>入荷予定/発注実績一覧プレビュー</title>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<link rel="StyleSheet" type="text/css" href="ghr190.css">
<script type="text/javascript" src="<% = JQUERY_JS_PATH %>"></script>
<script type="text/javascript" src="<% = TABLET_JS_PATH %>"></script>
<script type="text/javascript" src="<% = JS_COMMON_JS_PATH %>"></script>
<%
Call asHTMLiScrollScript(xHeaderHeight, 0)
Call asCrwJavaScript()
Call csGetCookie()
%>
<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "入荷予定一覧" %>
	return true;
}
-->
</script>
</head>
<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<div id="header">
	<%'ﾍｯﾀﾞｰ処理
	Call asMakeTabletMeisaiHtml_Header()%>
</div>

<div id="wrapper">
    <div id="scroller">
		<div id="divMain">
			<%'ﾒｲﾝ処理
			Call asMakeTabletMeisaiHtml_Meisai()%>
		</div>
		<%'Wait画像
		Call csCommonAjaxWaitHtml()%>
    </div>
</div>

<div id="footer">
</div>

</body>
</html>
<%
End Sub


Sub asMakeTabletMeisaiHtml_Header()
'************************************************************************
'*	関数名		: Sub asMakeTabletMeisaiHtml_Header()
'*	機能概要	: Tablet 明細表示(ﾍｯﾀﾞｰ部)
'*	引数		: 無し
'*	備考		: 
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
%>
	<div id="headerBlack">
    <table height="75px" width="100%" valign="middle">
    <tr>
		<td align="left">
		<table>
			<tr>
				<td>
					<div id="divCloseBtn" style="; width:70px; height:48px; position:relative; top:0px; left:0px;">
						<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
						<font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
						<script>
						<!--
						cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
						cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
						-->
						</script>
					</div>
				</td>
				<td>
					<div id="divCloseBtn2" style=";width:83px; height:48px; position:relative; top:0px; left:0px;">
						<canvas id="cvsMenuBtn" width="100px" height="48px"></canvas>
						<font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
						<script>
						<!--
						cfArrowBoxFill("cvsMenuBtn", 110, 48, 16, 4, "left");
						cfArrowBoxStroke("cvsMenuBtn", 110, 48, 16, 4, "left", "black");
						-->
						</script>
					</div>
				</td>
				<td>
				    <div id="divBackBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
				        <canvas id="cvsBackBtn" width="80px" height="48px"></canvas>
				        <font class="arrowBtn" onclick="frmBack.submit();">戻　る</font>
				        <script>
				        <!--
				        cfArrowBoxFill("cvsBackBtn", 80, 48, 16, 4, "left");
				        cfArrowBoxStroke("cvsBackBtn", 80, 48, 16, 4, "left", "black");
				        -->
				        </script>
				    </div>
				</td>
			</tr>
		</table>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
		<%'戻るボタン押下%>
		<form action="list_ipad.asp" method="post" name="frmBack" target="_self" onsubmit="return false;">
			<input type="hidden" name="nmCalender"	value="<%=Request("nmCalender")%>">	<!--基点日-->
			<input type="hidden" name="selKigyo"	value="<%=Request("selKigyo")%>">	<!--企業CD-->
			<input type="hidden" name="selTenpo"	value="<%=Request("selTenpo")%>">	<!--店舗CD-->
			<input type="hidden" name="selBumon"	value="<%=Request("selBumon")%>">	<!--部門CD-->
			<input type="hidden" name="selKamoku"	value="<%=Request("selKamoku")%>">	<!--科目CD-->
			<input type="hidden" name="selShiire"	value="<%=Request("selShiire")%>">	<!--仕入先CD-->
		</form>

		</td>
		<td align="right" style="padding-right:10px;">
            <table width="100px" class="tblSubmitBtn" align="right" onclick="afMeisaiPreview();">
                <tr><td nowrap align="center">プレビュー</td></tr>
            </table>
		</td>
		<form name="frmPreviw" method="post" onsubmit="return false;">
			<input type="hidden" name="hidPhase"	value="3">
			<input type="hidden" name="hidDateTime"	value="<%=apstrSysDate%>">
			<input type="hidden" name="hidSessionID"value="<%=apintSessionID%>">
			<input type="hidden" name="hidNouhinDay"value="<%=apstrSelYMD%>">
			<%'検索条件引継項目(画面表示用)%>
			<input type="hidden" name="hidOrder"	value="<%=Request("hidOrder")%>">
			<input type="hidden" name="selKikan"	value="<%=Request("selKikan")%>">
			<input type="hidden" name="hidDispNaiyou"value="<%=Request("hidDispNaiyou")%>">
			<input type="hidden" name="hidKubun"	value="<%=Request("hidKubun")%>">
			<input type="hidden" name="hidTani"		value="<%=Request("hidTani")%>">
			<input type="hidden" name="hidDisp"		value="<%=Request("hidDisp")%>">
			<input type="hidden" name="hidHattyuCommentChkFlg"		value="<%=Request("hidHattyuCommentChkFlg")%>">
		</form>
		
    </tr>
	</table>
	</div>

<%	If aplngTenpoSelectCnt <> 0 Then%>
	<form name="frmTenpoList">
	<div class="divBackImage">
	<table>
	<tr><td>
	<table class="tbl_radius tblTenpoSelect">
	<tr>
	<td>
		<table>
<%		If Cstr(SESSION("PROCID")) = P_CON_SEE Then%>
		<tr>
			<td>企業名(R)</td>
			<td>：</td>
			<td id="tdKigyoName"><%=apstrTenpoSelect(2,aplngSelTenpoIdx)%></td>
		</tr>
<%		End If%>
<%		If Cstr(SESSION("PROCID")) = P_CON_SER Then%>
		<tr>
			<td>企業名(E)</td>
			<td>：</td>
			<td id="tdKigyoName"><%=apstrTenpoSelect(2,aplngSelTenpoIdx)%></td>
		</tr>
<%		End If%>
		<tr>
			<td>店舗名</td>
			<td>：</td>
			<td>
				<select name="selTenpoList" id="idTenpoList" onchange="asChangeTenpoList();" style="width:300px;">
				<%Call csMakeList(apstrTenpoSelect, 0, 1, aplngSelTenpoList, False, aplngTenpoSelectCnt)%>
				</select>
			</td>
		</tr>
		</table>
	</td>
	</tr>
	</table>
	</td>
	<td align="right">
		<input type="button" value="前のデータ" class="btnPageChange inputBtnColor" style="visibility:hidden;" onclick="asChangeNextBack(-1);" id="idbtnBack" name="btnBack">
	</td>
	</td>
	<td align="right">
		<input type="button" value="次のデータ" class="btnPageChange inputBtnColor" style="visibility:hidden;" onclick="asChangeNextBack(1);" id="idbtnNext" name="btnNext">
	</td>
	</tr>
	</table>
	</div>
	
	<input type="hidden" name="selTenpoIdx">
	<input type="hidden" name="hidPhase"	value="2">
	<input type="hidden" name="hidDateTime"	value="<%=apstrSysDate%>">
	<input type="hidden" name="hidSessionID"value="<%=apintSessionID%>">
	<input type="hidden" name="hidNouhinDay"value="<%=apstrSelYMD%>">
	<%'検索条件引継項目(画面表示用)%>
	<input type="hidden" name="hidOrder"	value="<%=Request("hidOrder")%>">
	<input type="hidden" name="selKikan"	value="<%=Request("selKikan")%>">
	<input type="hidden" name="hidDispNaiyou"value="<%=Request("hidDispNaiyou")%>">
	<input type="hidden" name="hidKubun"	value="<%=Request("hidKubun")%>">
	<input type="hidden" name="hidTani"		value="<%=Request("hidTani")%>">
	<input type="hidden" name="hidDisp"		value="<%=Request("hidDisp")%>">
	<input type="hidden" name="hidMeisaiFlg"value="1">
	<input type="hidden" name="hidHattyuCommentChkFlg" value="<%=Request("hidHattyuCommentChkFlg")%>">	
	<%'検索条件引継項目(戻る用)%>
	<input type="hidden" name="nmCalender"	value="<%=Request("nmCalender")%>">	<!--基点日-->
	<input type="hidden" name="selKigyo"	value="<%=Request("selKigyo")%>">	<!--企業CD-->
	<input type="hidden" name="selTenpo"	value="<%=Request("selTenpo")%>">	<!--店舗CD-->
	<input type="hidden" name="selBumon"	value="<%=Request("selBumon")%>">	<!--部門CD-->
	<input type="hidden" name="selKamoku"	value="<%=Request("selKamoku")%>">	<!--科目CD-->
	<input type="hidden" name="selShiire"	value="<%=Request("selShiire")%>">	<!--仕入先CD-->
	</form>
<%	End If%>
<%
End Sub


Sub asMakeTabletMeisaiHtml_Meisai()
'************************************************************************
'*	関数名		: Sub asMakeTabletMeisaiHtml_Meisai()
'*	機能概要	: Tablet 明細表示(明細部)
'*	引数		: 無し
'*	備考		: 
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'************************************************************************
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim xIndex			'ｲﾝﾃﾞｯｸｽ2
Dim xNouhinDate()	'日付ﾃﾞｰﾀ
Dim xDateWidth		'納品日の横幅(％)
Dim xKeyHeader		'ｷｰﾍｯﾀﾞｰ名称
Dim xMeisaiHeader	'明細ﾍｯﾀﾞｰ名称
Dim xTaniHeader		'単位ﾍｯﾀﾞｰ名称
Dim xMeisaiSum		'明細合計
Dim xBackBumon		'前回部門CD
Dim xBackKamoku		'前回科目CD
Dim xBackKeyCd		'前回ｷｰCD
Dim xColSpan		'横幅数
Dim xMeisaiClass	'明細ﾃﾞｰﾀClass
Dim xZenHattyuCommentNouhinBi
Dim xHattyuCommentHtmlTojiSyutyuryokuFlg	'発注コメントHTML表示部しめ部分表示 0:未 1:済
Dim xHattyuCommentDisp	'発注コメント表示用 (改行処理後)


	'納品日の再セット
	xDateWidth = 50/(CInt(Trim(CStr(Request("selKikan")))))
	Redim xNouhinDate(2,CInt(Trim(CStr(Request("selKikan"))))-1)
	For xIdx = 1 To CInt(Trim(CStr(Request("selKikan"))))
		xNouhinDate(2,xIdx-1) = ""
		If xIdx = 1 Then
			'最初の列
			xNouhinDate(0,xIdx-1) = Right(apstrReportData(P_CON_NOUHINBI_1,0),5)
			xNouhinDate(1,xIdx-1) = "(" & WeekDayName(Weekday(apstrReportData(P_CON_NOUHINBI_1,0)),True) & ")"
		Else
			xNouhinDate(0,xIdx-1) = Right(apstrReportData(P_CON_NOUHINBI_1 + xIdx - 1,0),5)
			xNouhinDate(1,xIdx-1) = "(" & WeekDayName(Weekday(apstrReportData(P_CON_NOUHINBI_1 + xIdx - 1,0)),True) & ")"
		End If
		'文字色の設定
		If xNouhinDate(1,xIdx-1) = "(土)" Then
			xNouhinDate(1,xIdx-1) = Replace(xNouhinDate(1,xIdx-1),"土","<font class='ColorSaturday'>土</font>")
		End If
		If xNouhinDate(1,xIdx-1) = "(日)" Then
			xNouhinDate(1,xIdx-1) = Replace(xNouhinDate(1,xIdx-1),"日","<font class='ColorSunday'>日</font>")
		End If
	Next

	'◆◆各ﾍｯﾀﾞｰ名称の設定◆◆◆◆◆◆
	xKeyHeader = ""
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 1, 2, 3, 4, 5, 6, 11
			xKeyHeader = "仕入先"
		Case 7
			xKeyHeader = "食材"
	End Select

	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 14, 15, 16
			xMeisaiHeader = "食材"
		Case 7, 11
			xMeisaiHeader = "店舗"
		Case 12, 13
			xMeisaiHeader = "仕入先"
	End Select
	
	If Trim(CStr(Request("hidTani"))) = "1" Then
		xTaniHeader = "単価<br>単位"
	Else
		xTaniHeader = "発注<br>単位"
	End If
	
	'◆◆colspanの設定◆◆
	xColSpan = 1
	If Trim(CStr(Request("hidDisp"))) <> "0" Then
		'食材CDを表示させる
		xColSpan = xColSpan + 1
	End If
	'表示する日にち
	xColSpan = xColSpan + CInt(Trim(CStr(Request("selKikan"))))
	'合計
	xColSpan = xColSpan + 1
	If Trim(CStr(Request("hidDispNaiyou"))) = "0" Then
		'表示内容が数量の場合
		xColSpan = xColSpan + 1
	End If

%>
<%If Cstr(apintPhase) = "2" Then%>
	<script Language="JavaScript">
	<!--
		$(function(){
		<%If cfEnable_iScroll() Then%>
			//iScrollのﾘｾｯﾄ
			setTimeout(function () { myScroll.refresh(); }, 0);
			//iScrollをﾄｯﾌﾟに移動
			myScroll.scrollTo(0,0,'0');
		<%End If%>

		<%If Cstr(SESSION("PROCID")) = P_CON_SEE Or Cstr(SESSION("PROCID")) = P_CON_SER Then%>
			//ｼﾞｰ・ｻﾞｰのとき、企業名称
			$("#tdKigyoName").html('<%=apstrKigyoName%>');
		<%End If%>

			//次へ前へボタン制御
			asSetNextBackButton();
		})
	-->
	</script>
<%End If%>

	<table width="98%" align="center" cellpadding="3" style="margin-left:10px; margin-right:10px;">
	
<%
xBackBumon  = ""	'前回部門CD
xBackKamoku = ""	'前回科目CD
xBackKeyCd  = ""	'前回ｷｰCD
For xIdx = 0 To Ubound(apstrReportData,2)
	If Cstr(apstrReportData(P_CON_BUMONCD,xIdx)) <> xBackBumon Or Cstr(apstrReportData(P_CON_KAMOKUCD,xIdx)) <> xBackKamoku Then
		If xIdx <> 0 Then%>
			<%'発注コメント表示時で最後の行が明細データがなく発注コメントだった場合のレイアウト調整%>
			<%if xHattyuCommentHtmlTojiSyutyuryokuFlg = 0 and apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx -1) = "0" then		  %>
			<!--発注コメント表示締め部-->
							</table>
						</td>
					</tr>
			<%end if%>
		
		</table>
		</td>
	</tr>
	<tr><td>&nbsp;</td></tr>
<%		End If%>
	<tr>
		<td>
		<table align="center" width="100%" class="tbl_radius tbl_shadow tbl_border">
		<%'**** 部門・科目ヘッダ ↓↓ ***********************************************%>
<%		If Cstr(apstrReportData(P_CON_BUMONCD,xIdx)) <> "0" Or Cstr(apstrReportData(P_CON_KAMOKUCD,xIdx)) <> "0" Then%>
		<tr>
			<td colspan="<%=xColSpan%>" class="BumonKamokuColor">
			<table width="100%" border="0">
<%			If Cstr(apstrReportData(P_CON_BUMONCD,xIdx)) <> "0" Then%>
			<tr>
				<td align="left" valign="top" width="70px" nowrap>部門名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_BUMONCD,xIdx)%>&nbsp;&nbsp;<%=apstrReportData(P_CON_BUMONNAME,xIdx)%></td>
			</tr>
<%			End If%>
<%			If Cstr(apstrReportData(P_CON_KAMOKUCD,xIdx)) <> "0" Then%>
			<tr>
				<td align="left" valign="top" width="70px" nowrap>科目名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_KAMOKUCD,xIdx)%>&nbsp;&nbsp;<%=apstrReportData(P_CON_KAMOKUNAME,xIdx)%></td>
			</tr>
<%			End If%>
			</table>
			</td>
		</tr>
<%		End If%>
		<%'**** 部門・科目ヘッダ ↑↑ ***********************************************%>
<%	End If
	If Cstr(apstrReportData(P_CON_HEADDER_KEY,xIdx)) <> xBackKeyCd Or _
	   Cstr(apstrReportData(P_CON_BUMONCD,xIdx)) <> xBackBumon Or _
	   Cstr(apstrReportData(P_CON_KAMOKUCD,xIdx)) <> xBackKamoku Then%>
		<%'**** 仕入先ヘッダ     ↓↓ ***********************************************%>
<%		If xKeyHeader <> "" Then%>
		<tr>
			<td colspan="<%=xColSpan%>" class="KeyColor">
			<table width="100%" border="0">
			<tr>
				<td align="left" valign="top" width="70px" nowrap><%=xKeyHeader%>名</td>
				<td align="left" valign="top" width="10px">：</td>
				<td align="left" valign="top" width="*"><%=apstrReportData(P_CON_HEADDER_CD,xIdx)%>&nbsp;&nbsp;<%=apstrReportData(P_CON_HEADDER_NAME,xIdx)%></td>
			</tr>
			</table>
			</td>
		</tr>
<%		End If%>
		<%'**** 仕入先ヘッダ     ↑↑ ***********************************************%>



		<%'**** 発注コメントヘッダ     ↓↓ ***********************************************%>
	<%'発注コメント表示内容加工%>
	<%if apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx) = "0" then	
			xZenHattyuCommentNouhinBi = ""
		%>
		<!--発注コメントヘッダー部-->
		<tr>
			<td colspan="<%=xColSpan%>" class="TrHattyuCommentTitle">
				<table width="100%" border="0">
					<tr>
						<td align="left" valign="top" width="*" nowrap>&lt;&lt;発注コメント&gt;&gt;</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td colspan="<%=xColSpan%>" class="TrHattyuCommentMeisai">
				<table width="100%" border="0">
		<%
			xHattyuCommentHtmlTojiSyutyuryokuFlg = 0
		end if
		%>
		<%'**** 発注コメントヘッダ     ↑↑ ***********************************************%>

		<%'**** 明細ヘッダ       ↓↓ ***********************************************%>
	<%if apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx) = "1" then		  %>	 
		<tr>
<%		If Trim(CStr(Request("hidDisp"))) <> "0" Then%>
			<!--明細CD-->
			<td nowrap rowspan="2" class="cell_field_head fntCenter fntBottom"><%=xMeisaiHeader%>コード</td>
<%		End If%>
			<!--明細名称-->
			<td rowspan="2" class="cell_field_head fntCenter fntBottom"><%=xMeisaiHeader%>名称</td>
			<!--日付-->
<%		For xIndex = 0 To Ubound(xNouhinDate,2)%>
			<td width="<%=xDateWidth%>%" class="cell_field2_head_<%=xIndex Mod 2%> tdDateHeight fntCenter"><%=xNouhinDate(0,xIndex)%></td>
<%		Next%>
			<!--合計-->
			<td nowrap rowspan="2" class="MeisaiSum_head fntCenter fntBottom">合計</td>
<%		If Trim(CStr(Request("hidDispNaiyou"))) = "0" Then
			'表示内容が数量の場合%>
			<!--単位-->
			<td rowspan="2" class="MeisaiSum_head fntCenter fntBottom"><%=xTaniHeader%></td>
<%		End If%>
		</tr>
		<tr>
			<!--日付-->
<%		For xIndex = 0 To Ubound(xNouhinDate,2)%>
			<td width="<%=xDateWidth%>%" class="cell_field2_head_<%=xIndex Mod 2%> tdDateHeight fntCenter"><%=xNouhinDate(1,xIndex)%></td>
<%		Next%>
		</tr>
	<%end if%>
		<%'**** 明細ヘッダ   ↑↑↑↑ ***********************************************%>

<%	End If%>

		<%'**** 発注コメント明細     ↓↓ ***********************************************%>
	<%if apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx) = "0" then	%>
		<!--発注コメント明細部-->
		<tr>
			<td colspan="<%=xColSpan%>">
				<table width="100%" border="0"border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td width="80px" align="left" valign="top">
							<%if apstrReportData(P_CON_HC_NOUHINBI,xIdx) = xZenHattyuCommentNouhinBi then%>
								&nbsp;
							<%else%>
								&nbsp;<%=apstrReportData(P_CON_HC_NOUHINBI,xIdx)%>
							<%end if%>
						</td>
						<td width="5px" align="left" valign="top">
							：
						</td>
						<%									
					'発注コメント加工
						xHattyuCommentDisp = Replace(apstrReportData(P_CON_HC,xIdx), vbCrLf, "<br>")
						if xHattyuCommentDisp = apstrReportData(P_CON_HC,xIdx) then
							xHattyuCommentDisp = Replace(apstrReportData(P_CON_HC,xIdx), vbCr, "<br>")
						end if
						if xHattyuCommentDisp = apstrReportData(P_CON_HC,xIdx) then
							xHattyuCommentDisp = Replace(apstrReportData(P_CON_HC,xIdx), vbLf, "<br>")
						end if
						%>
						<td width="*" align="left" valign="top"><%=xHattyuCommentDisp%></td>
					</tr>
				</table>
			</td>
		</tr>
		<%
			xZenHattyuCommentNouhinBi = apstrReportData(P_CON_HC_NOUHINBI,xIdx)
	  end if%>	
		<%'**** 発注コメント明細     ↑↑ ***********************************************%>

		<%'**** 明細情報     ↓↓↓↓ ***********************************************%>
	<%if apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx) = "1" then		  %>	 
	
		<%if apstrReportData(P_CON_HC_DISPFLG,xIdx) = "1" and xHattyuCommentHtmlTojiSyutyuryokuFlg = 0 then		  %>
		<!--発注コメント表示締め部-->
						</table>
					</td>
				</tr>
		<%
			xHattyuCommentHtmlTojiSyutyuryokuFlg = 1
			
		'**** 明細ヘッダ  (発注コメント有の時ここを通る）     ↓↓ ***********************************************%>
		<%if apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,xIdx) = "1" then		  %>	 
			<tr>
	<%		If Trim(CStr(Request("hidDisp"))) <> "0" Then%>
				<!--明細CD-->
				<td nowrap rowspan="2" class="cell_field_head fntCenter fntBottom"><%=xMeisaiHeader%>コード</td>
	<%		End If%>
				<!--明細名称-->
				<td rowspan="2" class="cell_field_head fntCenter fntBottom"><%=xMeisaiHeader%>名称</td>
				<!--日付-->
	<%		For xIndex = 0 To Ubound(xNouhinDate,2)%>
				<td width="<%=xDateWidth%>%" class="cell_field2_head_<%=xIndex Mod 2%> tdDateHeight fntCenter"><%=xNouhinDate(0,xIndex)%></td>
	<%		Next%>
				<!--合計-->
				<td nowrap rowspan="2" class="MeisaiSum_head fntCenter fntBottom">合計</td>
	<%		If Trim(CStr(Request("hidDispNaiyou"))) = "0" Then
				'表示内容が数量の場合%>
				<!--単位-->
				<td rowspan="2" class="MeisaiSum_head fntCenter fntBottom"><%=xTaniHeader%></td>
	<%		End If%>
			</tr>
			<tr>
				<!--日付-->
	<%		For xIndex = 0 To Ubound(xNouhinDate,2)%>
				<td width="<%=xDateWidth%>%" class="cell_field2_head_<%=xIndex Mod 2%> tdDateHeight fntCenter"><%=xNouhinDate(1,xIndex)%></td>
	<%		Next%>
			</tr>
		<%end if%>
		<%'**** 明細ヘッダ   ↑↑↑↑ ***********************************************
		 end if%>
	
<%	If Cstr(Trim(apstrReportData(P_CON_MEISAI_CD,xIdx))) <> "" Then
		'通常明細
		xMeisaiClass = ""
	Else
		'合計明細
		xMeisaiClass = "_sum"
	End If%>
		<tr>
<%	If Trim(CStr(Request("hidDisp"))) <> "0" Then%>
			<!--明細CD-->
			<td nowrap class="cell_field<%=xMeisaiClass%>"><%=apstrReportData(P_CON_MEISAI_CD,xIdx)%></td>
<%	End If%>
			<!--明細名称-->
			<td class="cell_field<%=xMeisaiClass%>"><%=apstrReportData(P_CON_MEISAI_NAME,xIdx)%></td>
			<!--数量/金額-->
<%	xMeisaiSum = 0
	For xIndex = 0 To Ubound(xNouhinDate,2)
		If Cstr(Trim(Request("hidDispNaiyou"))) = "0" Then%>
			<td nowrap width="<%=xDateWidth%>%" align="right" class="cell_field2<%=xMeisaiClass%>_<%=xIndex Mod 2%>"><%=apstrReportData(P_CON_NOUHIN_1 + xIndex,xIdx)%></td>
<%		Else%>
			<td nowrap width="<%=xDateWidth%>%" align="right" class="cell_field2<%=xMeisaiClass%>_<%=xIndex Mod 2%>"><%=FormatNumber(apstrReportData(P_CON_NOUHIN_1 + xIndex,xIdx),False,False,False,True)%></td>
<%		End If
		'*** 合計の計算 ***
		If IsNull(apstrReportData(P_CON_NOUHIN_1 + xIndex,xIdx)) = False Then
			xMeisaiSum = xMeisaiSum + Ccur(apstrReportData(P_CON_NOUHIN_1 + xIndex,xIdx))
		End If
	Next
	If Cstr(Trim(Request("hidDispNaiyou"))) = "0" Then
		'表示内容が数量の場合%>
			<!--合計-->
			<td nowrap align="right" class="MeisaiSum<%=xMeisaiClass%>"><%=xMeisaiSum%></td>
			<!--単位-->
			<td nowrap class="MeisaiSum<%=xMeisaiClass%> fntCenter fntBottom"><%=afSetTani(xIdx)%></td>
<%	Else
		'表示内容が金額の場合%>
			<!--合計-->
			<td nowrap align="right" class="MeisaiSum<%=xMeisaiClass%>"><%=FormatNumber(xMeisaiSum,False,False,False,True)%></td>
<%	End If%>
		</tr>
	<%end if%>
		<%'**** 明細情報     ↑↑↑↑ ***********************************************%>

<%	xBackBumon  = Cstr(apstrReportData(P_CON_BUMONCD,xIdx))
	xBackKamoku = Cstr(apstrReportData(P_CON_KAMOKUCD,xIdx))
	xBackKeyCd  = Cstr(apstrReportData(P_CON_HEADDER_KEY,xIdx))
Next%>

<%'発注コメント表示時で最後の行が明細データがなく発注コメントだった場合のレイアウト調整%>
<%if apstrReportData(P_CON_HC_DISPFLG,Ubound(apstrReportData,2)) = "1" and xHattyuCommentHtmlTojiSyutyuryokuFlg = 0 _
	and apstrReportData(P_CON_OUTPUTSUBSTANCEFLG,Ubound(apstrReportData,2)) = "0" then		  %>
<!--発注コメント表示締め部-->
				</table>
			</td>
		</tr>
<%end if%>

		</table>
		</td>
	</tr>
	<tr><td>&nbsp;</td></tr>
	</table>
<%
End Sub


Sub asHTMLiScrollScript(xHeaderHeight, xFooterHeight)
'************************************************************************
'*	関数名		: Sub csHTMLiScrollScript()
'*	機能概要	: iScroll利用画面用のスクリプトを作成(背景色無し)
'*	引数		: xHeaderHeight : ヘッダの高さ(px)
'*				: xFooterHeight : フッタの高さ(px)
'*	備考		: csHTMLiScrollScriptの背景色無しver
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'************************************************************************

If cfEnable_iScroll() = True Then
'▼▼▼iScroll使用可 の場合▼▼▼
%>
<script src="../../common/javascript/iscrollv4.js?v4"></script>
<script Language="JavaScript">
<!--
var myScroll;
function loaded() {
    myScroll = new iScroll('wrapper', {hScroll:false, hScrollbar:false});
}
document.addEventListener('touchmove', function (e) { e.preventDefault(); }, false);
document.addEventListener('DOMContentLoaded', loaded, false);

$(function(){
	//iscroll時textboxｶｰｿﾙの挙動がおかしいため、textbox以外touch時にﾌｫｰｶｽ外す処理を追加
	$('#wrapper').bind('touchstart', function(e) {
		$('#wrapper').find('input[type="number"],input[type="text"]').each(function(i) {
			this.blur();
		});
	});
})

//-->
</script>
<style type="text/css" media="all">
#header {
	position:absolute; z-index:2;
	top:0; left:0;
    width: 100%;
    height: <%= xHeaderHeight%>px;
    padding:0;
    vertical-align:middle;
//  background: -webkit-gradient(linear, center top, center bottom, from(#666666), to(#000000));
}
#wrapper {
	position:absolute; z-index:1;
	top:<%= xHeaderHeight%>px; bottom:<%= xFooterHeight%>px; left:0;
    //position:relative;  /* On older OS versions "position" and "z-index" must be defined (absolute | relative), */
    z-index:1;          /* it seems that recent webkit is less picky and works anyway. */
    width:100%;
    overflow:auto;
    //overflow:hidden;
}
#scroller {
	position:absolute; z-index:1;
    width:100%;
    -webkit-tap-highlight-color:rgba(0,0,0,0);
    //float:left;
    padding:0;
}
#footer {
	position:absolute; z-index:2;
	bottom:0; left:0;
    width: 100%;
    height: <%= xFooterHeight%>px;
    padding: 0;
    background: -webkit-gradient(linear, center top, center bottom, from(#666666), to(#000000));
}
</style>
<%
'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲

Else
'▼▼▼iScroll使用不可 の場合▼▼▼%>
<style type="text/css" media="all">
#header {
	position:fixed; z-index:3;
	top:0; left:0;
    width: 100%;
    height: <%= xHeaderHeight%>px;
    padding:0;
    vertical-align:middle;
//  background: -webkit-gradient(linear, center top, center bottom, from(#666666), to(#000000));
}
#wrapper {
//	position:absolute; z-index:1;
	padding-top:<%= xHeaderHeight%>px; padding-bottom:<%= xFooterHeight%>px; left:0;
    //position:relative;  /* On older OS versions "position" and "z-index" must be defined (absolute | relative), */
    z-index:1;          /* it seems that recent webkit is less picky and works anyway. */
    width:100%;
    overflow:auto;
    //overflow:hidden;
}
#scroller {
//	position:absolute; z-index:1;
	z-index:2;
    width:100%;
    -webkit-tap-highlight-color:rgba(0,0,0,0);
    //float:left;
    padding:0;
}
#footer {
	position:absolute; z-index:2;
	position:fixed; z-index:1;
	bottom:0; left:0;
    width: 100%;
    height: <%= xFooterHeight%>px;
    padding: 0;
    background: -webkit-gradient(linear, center top, center bottom, from(#666666), to(#000000));
}
</style>
<%
End If
%>

<%
End Sub


Function afSetTani(vIdx)
'************************************************************************
'*	関数名		: Function afSetTani()
'*	機能概要	: 表示する単位を設定
'*	引数		: vIdx:ｲﾝﾃﾞｯｸｽ
'*	戻り値		: 表示する単位
'*	備考		: 
'*	更新履歴	: Rev 11.10.21 新規作成 by 神田
'************************************************************************
Dim xReturn

	If Cstr(Trim(apstrReportData(P_CON_TANNI,vIdx))) <> "" Then
		'単位を返す
		xReturn = Cstr(Trim(apstrReportData(P_CON_TANNI,vIdx)))
	Else
		'ﾍｯﾀﾞｰ名称2を返す
		if isnull(apstrReportData(P_CON_HEADDER_NAME2,vIdx)) then 
			xReturn = ""
		else
			xReturn = Cstr(Trim(apstrReportData(P_CON_HEADDER_NAME2,vIdx)))
		end if
	End If

	afSetTani = xReturn

End Function


Sub asDisplayMsg(vintMsgCd)
'************************************************************************
'*	関数名		: asDisplayMsg()
'*	機能概要	: メッセージ表示HTML文作成
'*	引数		: vintMsgCd:メッセージCD
'*	備考		:
'*	更新履歴	: 2011/03/22 Rev 11.3.16 新規作成 by 神田
'************************************************************************
Dim xMsg
Dim xHeight
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
	Select Case vintMsgCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select

	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		xHeight = "-100px"
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xHeight = "-30px"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>入荷予定/発注実績一覧プレビュー</title>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<script type="text/javascript" src="<% = JQUERY_JS_PATH %>"></script>
<script type="text/javascript" src="<% = TABLET_JS_PATH %>"></script>
</head>

<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">

<header class="global-header">
    <table height="100%" width="100%" valign="middle">
    <tr>
        <td align="left">
		<%If cfEqDeviceType(G_CON_DEVICE_TABLET) And Cstr(Trim(Request("hidMeisaiFlg"))) <> "1" Then%>
			<input type="button" value="閉じる" onclick="top.window.close();"
			 style="font-size:14pt;width:120px;height:50px;">
		<%End If%>
		<%If cfEqDeviceType(G_CON_DEVICE_TABLET) And Cstr(Trim(Request("hidMeisaiFlg"))) = "1" Then%>
            <div id="divCloseBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
                <canvas id="cvsTopBtn" width="80px" height="48px"></canvas>
				<font class="arrowBtn" onclick="frmBack_ipad.submit();">戻　る</font>
				<script>
				<!--
				cfArrowBoxFill("cvsTopBtn", 80, 48, 16, 4, "left");
				cfArrowBoxStroke("cvsTopBtn", 80, 48, 16, 4, "left", "black");
				-->
				</script>
            </div>
        <%End If%>
		<%'  Case G_CON_IPHONE%>
		<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
            <div id="divCloseBtn" style="width:65px; height:36px; position:relative; top:0px; left:0px;">
                <canvas id="cvsTopBtn" width="65px" height="36px"></canvas>
				<font class="arrowBtn" onclick="frmBack_iphone.submit();">戻　る</font>
				<script>
				<!--
				cfArrowBoxFill("cvsTopBtn", 65, 36, 9, 4, "left");
				cfArrowBoxStroke("cvsTopBtn", 65, 36, 9, 4, "left", "black");
				-->
				</script>
            </div>
        <%End If%>
		<%'End Select%>
        </td>
    </tr>
    </table>

	<%'戻るボタン(Tablet)押下%>
	<form action="list_ipad.asp" method="post" name="frmBack_ipad" target="_self" onsubmit="return false;">
		<input type="hidden" name="nmCalender"	value="<%=Request("nmCalender")%>">	<!--基点日-->
		<input type="hidden" name="selKigyo"	value="<%=Request("selKigyo")%>">	<!--企業CD-->
		<input type="hidden" name="selTenpo"	value="<%=Request("selTenpo")%>">	<!--店舗CD-->
		<input type="hidden" name="selBumon"	value="<%=Request("selBumon")%>">	<!--部門CD-->
		<input type="hidden" name="selKamoku"	value="<%=Request("selKamoku")%>">	<!--科目CD-->
		<input type="hidden" name="selShiire"	value="<%=Request("selShiire")%>">	<!--仕入先CD-->
	</form>
	<%'戻るボタン押下%>
	<form action="list_iphone.asp" method="post" name="frmBack_iphone" target="_self" onsubmit="return false;">
		<input type="hidden" name="nmCalender"	value="<%=Request("nmCalender")%>">	<!--基点日-->
		<input type="hidden" name="selKigyo"	value="<%=Request("selKigyo")%>">	<!--企業CD-->
		<input type="hidden" name="selTenpo"	value="<%=Request("selTenpo")%>">	<!--店舗CD-->
		<input type="hidden" name="selBumon"	value="<%=Request("selBumon")%>">	<!--部門CD-->
		<input type="hidden" name="selKamoku"	value="<%=Request("selKamoku")%>">	<!--科目CD-->
		<input type="hidden" name="selShiire"	value="<%=Request("selShiire")%>">	<!--仕入先CD-->
	</form>

</header>


<%If vintMsgCd = 999 Then
  'SVFServerError
  Call SendRunReportError()%>

<%Else%>
<div class="global-main">
    <table align="center" valign="middle" width="100%" height="100%" cellpadding="0" cellspacing="0">
    <tr>
        <td align="center" valign="middle">
			<font class="fontErrorMessage" style="position:relative;top:<%=xHeight%>;"><%=xMsg%></font>
        </td>
    </tr>
    </table>
</div>
<%End If%>

</body>
</html>

<%
End Sub
%>

