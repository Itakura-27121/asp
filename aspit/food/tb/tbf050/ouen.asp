<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouen.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../tbf050/message.asp"-->
<!--#INCLUDE FILE="../tbf050/ouen_js.asp"-->

<%
'************************************************************************
'*  ファイル名　　: ouen.asp
'*  機能概要　　　: 応援入力画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*  　　　　　　  : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*                : Rev 15.5.22 未締なのに締済みとなってしまうバグ対応 by 高木
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Const P_CON_TITLE = "応援入力"
Const KIRIAGE =  0
Const KIRISUTE = 1
Const P_CON_YEN = "円"
Const P_CON_KOTUHIFUTAN = "交通費負担："
Const P_CON_ERROR_NOT_RETRY = 98
Const P_CON_ERROR_RETRY = 99

Dim apShoriMode			'処理ﾓｰﾄﾞ(0:初期表示 1:更新)
Dim apSessionId			'ﾜｰｸ作成SESSIONID
Dim apCreateDate        'ﾜｰｸ作成作成日時
Dim apKigyoCd           '企業CD   
Dim apTenpoCd           '店舗CD
Dim apsSyainCd          '社員CD
Dim apYMD               '年月日
Dim apControl           '入力制御
Dim apShainTenpoCd      '社員所属店舗CD
Dim apShainBusyoCd      '社員所属部署CD
Dim apRndSyukkin        '出勤時間まるめ
Dim apRndTaikin         '退勤時間まるめ
Dim apMeisaiIndex       '明細画面のIndex
Dim apstrID             'プログラムID

Dim apOuenDataTbl()     '応援ﾃﾞｰﾀ
Dim apOuenDataCnt       '応援ﾃﾞｰﾀ数
Dim apTenpoDataTbl()	'店舗M
Dim apTenpoDataCnt	    '店舗Mﾃﾞｰﾀ数
Dim apBusyoDataTbl()	'部署M
Dim apintMsgCd          'ﾒｯｾｰｼﾞCD

Dim apKintaiDataTbl()   '応援ﾃﾞｰﾀ
Dim apKintaiDataCnt     '応援ﾃﾞｰﾀ数
Dim apJitenDataTbl()    '自店交通費ﾃﾞｰﾀ
Dim apJitenDataCnt      '自店交通費ﾃﾞｰﾀ数
Dim apJyugyoinDataTbl() '従業員ﾃﾞｰﾀ
Dim apJyugyoinDataCnt   '従業員ﾃﾞｰﾀ数
Dim apRowIndexOuen      '応援入力行数
Dim apBushoCd           '部署CD   
Dim apClearOnOff        'ｸﾘｱﾎﾞﾀﾝ保持
Dim apKotuhiSiharaimoto '交通費支払元
Dim apSelTenpoOuenData()'応援入力選択店舗ﾃﾞｰﾀ
Dim apOuenDataTmpTbl()  '応援一時ﾃﾞｰﾀ
Dim apblnOnlyKigyoBusho '部署管理単位判定ﾌﾗｸﾞ(0:部署管理単位＝1である店舗が企業内にない/1:部署管理単位＝1である店舗が企業内にある)


	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfValidateSessionConnection() Then
	    Response.End
	End If
	
	'ﾒｲﾝ処理
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名　　　  : Sub asMain()
'*  機能概要　　  : ﾒｲﾝ処理
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.20 新規作成 by 西野
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  更新履歴　　  : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 新規作成 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xTenpoCd            '応援先店舗CD          
Dim xBusyoCd            '応援先部署CD
Dim xStart              '開始時間
Dim xEnd                '終了時間
Dim xMoney              '交通費
Dim xShiharai           '支払元
Dim xRowIndex           '行数
Dim xTotalCnt           '全応援登録数
Dim xCnt                '応援登録数
Dim xIdx
Dim xGyo                '応援入力行数
Dim xIdxOuen            '従業員情報数
Dim xIdxTenpo           '応援入力選択店舗数
Dim xIdxJiten           '自店交通費のみIndex
Dim xJitenCnt           '自店交通費のみ数
Dim xIdxRe              '自店交通費再カウント
Dim xJitenKotuhi        '自店交通費
Dim xTenpoCdBefore      '前回選択店舗
Dim xMoneyBefore        '前回応援交通費
Dim xJitenKotuhiBefore  '前回自店交通費
Dim xJitenKotuhiMst     '自店交通費ﾏｽﾀﾃﾞｰﾀ取得ﾌﾗｸﾞ
Dim xJitenKotuhiClr     '自店交通費ﾏｽﾀﾃﾞｰﾀｸﾘｱﾌﾗｸﾞ
Dim xJitenFlg
Dim xKotuhiKasanKubun   '交通費加算区分
    		
	'POSTされた値を取得
	apShoriMode			= Trim(CStr(Request("ShoriMode")))
	apSessionId			= Trim(CStr(Request("SessionId")))
	apCreateDate	    = Trim(CStr(Request("CreateDate")))
	apKigyoCd			= Trim(CStr(Request("KigyoCd")))
	apTenpoCd			= Trim(CStr(Request("TenpoCd")))
	apsSyainCd			= Trim(CStr(Request("SyainCd")))
	apYMD			    = Trim(CStr(Request("YMD")))
	apControl			= Trim(CStr(Request("Control")))
	apShainTenpoCd		= Trim(CStr(Request("SyainTenpoCd")))
	apShainBusyoCd		= Trim(CStr(Request("SyainBusyoCd")))
	apRndSyukkin        = Trim(CStr(Request("RndSyukkin")))
	apRndTaikin			= Trim(CStr(Request("RndTaikin")))
	apMeisaiIndex       = Trim(CStr(Request("MeisaiIndex")))
    apRowIndexOuen      = 0
    apblnOnlyKigyoBusho = Trim(CStr(Request("OnlyKigyoBusho")))

    xKotuhiKasanKubun   = Trim(CStr(Request("KotuhiKasanKubun")))
	
    apstrID			    = Cstr(Session("PROCID"))

	If apShoriMode = "1" Then
		
		'保存処理
        If Trim(CStr(Request("RowIndex"))) <> "" Then
            xRowIndex	= CLng(Trim(CStr(Request("RowIndex"))))
        Else
            '行追加されたら最新明細行数取得
            xRowIndex	= CLng(Trim(CStr(Request("RowIndexOuen"))))
        End If
		xTenpoCd    = Split(CStr(Trim(CStr(Request("TenpoCd")))), CStr(vbTab))
		xBusyoCd    = Split(CStr(Trim(CStr(Request("BushoCd")))), CStr(vbTab))
		xStart		= Split(CStr(Trim(CStr(Request("Start")))), CStr(vbTab))
		xEnd		= Split(CStr(Trim(CStr(Request("End")))), CStr(vbTab))
		xMoney		= Split(CStr(Trim(CStr(Request("Money")))), CStr(vbTab))
		xShiharai	= Split(Trim(CStr(Request("Shiharai"))), vbTab)
	    xJitenKotuhi= CStr(Trim(CStr(Request("JitenKotuhi"))))
	    xJitenKotuhiBefore= CStr(Trim(CStr(Request("JitenKotuhiBefore"))))
	    xJitenKotuhiMst= CStr(Trim(CStr(Request("JitenKotuhiMst"))))
	    xJitenKotuhiClr= CStr(Trim(CStr(Request("JitenKotuhiClr"))))

	    '自店交通費ﾏｽﾀﾃﾞｰﾀ取得
        If xJitenKotuhiMst = "1" Then
            'ﾏｽﾀ値をｾｯﾄする場合、応援交通費をﾏｽﾀから取得
	        If (afGetJitenData(apJitenDataTbl, apJitenDataCnt)) Then
                xJitenKotuhi = apJitenDataTbl(2, xIdx)
                xJitenKotuhiBefore = 0
            End If
        End If
	    '自店交通費ｸﾘｱ
        If xJitenKotuhiClr = "1" Then
	        If (afGetJitenData(apJitenDataTbl, apJitenDataCnt)) Then
                xJitenKotuhi = 0
                xJitenKotuhiBefore = apJitenDataTbl(2, xIdx)
            End If
        End If

		'DB接続
		If Not(cfConnectDatabase) Then
			apintMsgCd = 99
			Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
			Exit Sub
		End If

		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
		objConn.BeginTrans
		
		'応援ﾃﾞｰﾀ削除
		If Not(afDeleteOuenData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			apintMsgCd = 99
			Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
			Exit Sub
		End If
		
		xTotalCnt = 0
		
		'取得応援ﾃﾞｰﾀ数分ﾙｰﾌﾟ:店舗CDがｾｯﾄしてあれば登録
		For xIdx = 0 to xRowIndex - 1
			If CLng(xTenpoCd(xIdx)) <> 0 Then
                '応援先店舗が所属店舗ならば交通費支払元を応援元に強制ｾｯﾄ
                If xTenpoCd(xIdx) = apShainTenpoCd Then
                    xShiharai(xIdx) = 0
                End If
                '応援ﾃﾞｰﾀ更新
				If Not(afInsertOuenData(xTenpoCd(xIdx), xBusyoCd(xIdx),xStart(xIdx),xEnd(xIdx),xMoney(xIdx),xShiharai(xIdx),xJitenKotuhi,xKotuhiKasanKubun,xCnt)) Then
					objConn.RollbackTrans
					Call cfCloseDatabase
					Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
					Exit Sub
				End If
                '勤怠ﾃﾞｰﾀ更新(自店交通費のみ更新)
                If Not(afUpdateKintaiData(xJitenKotuhi)) Then
					objConn.RollbackTrans
					Call cfCloseDatabase
					apintMsgCd = 99
					Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
					Exit Sub
                End If
            Else
                '自店交通費のみ反映
                If (Trim(CStr(Request("JitenKotuhiFlg"))) = "1") Then
                    '自店交通費のみ更新時
                    If xIdx = xRowIndex - 1 Then
                        If Not(afUpdateKintaiData(xJitenKotuhi)) Then
					        objConn.RollbackTrans
					        Call cfCloseDatabase
					        apintMsgCd = 99
					        Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
					        Exit Sub
                        End If
                        '応援ﾃﾞｰﾀ有にしない
                        xCnt = 0
                    End If
                End If
			End If
			xTotalCnt = xTotalCnt + xCnt
		Next
		
		'ｺﾐｯﾄ
		objConn.CommitTrans
		Call cfCloseDatabase
		
        apClearOnOff = 0

		'結果表示
		apintMsgCd = 12
		Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,xTotalCnt)

	Else

        '自店交通費取得(初期ﾃﾞｰﾀ)
	    If Not (afGetJitenData(apJitenDataTbl, apJitenDataCnt)) Then
		    Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
            Exit Sub
        End If


	    '勤怠ﾃﾞｰﾀの取得(一時保存されたﾃﾞｰﾀ)
		If Not(afGetKintaiData(apKintaiDataTbl, apKintaiDataCnt)) Then
		    Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
            Exit Sub
		End If

        '従業員情報取得
        If Not(afGetJyugyoinData(apJyugyoinDataTbl, apJyugyoinDataCnt)) Then
		    Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
            Exit Sub
        End If

        '店舗ﾏｽﾀの取得
	    If Not(afGetTenpoData(apTenpoDataTbl, apTenpoDataCnt)) Then
			Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
            Exit Sub
	    End If
	    
	    '部署ﾏｽﾀの取得
	    If Not(afGetBusyoData(apBusyoDataTbl)) Then
			Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
            Exit Sub
	    End If
	    
	    '応援ﾃﾞｰﾀの取得
		If Not(afGetOuenData(apOuenDataTbl, apOuenDataCnt)) Then
		    Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
            Exit Sub
		Else

        'ｼﾌﾄ反映時、応援ﾃﾞｰﾀ自店交通費のみ更新ﾃﾞｰﾀ
        If apOuenDataCnt > 1 Then
            xJitenCnt = 0
            xIdxRe = 0
            For xIdxJiten = 0 To apOuenDataCnt - 1
                If apOuenDataTbl(0, xIdxJiten) <> "0" Then
                    xJitenCnt = xJitenCnt + 1
                End If
            Next
            Redim apOuenDataTmpTbl(8, xJitenCnt -1)
            For xIdxJiten = 0 To apOuenDataCnt - 1
                If apOuenDataTbl(0, xIdxJiten) <> "0" Then
                    apOuenDataTmpTbl(0, xIdxRe) = apOuenDataTbl(0, xIdxJiten)
                    apOuenDataTmpTbl(1, xIdxRe) = apOuenDataTbl(1, xIdxJiten)
                    apOuenDataTmpTbl(2, xIdxRe) = apOuenDataTbl(2, xIdxJiten)
                    apOuenDataTmpTbl(3, xIdxRe) = apOuenDataTbl(3, xIdxJiten)
                    apOuenDataTmpTbl(4, xIdxRe) = apOuenDataTbl(4, xIdxJiten)
                    apOuenDataTmpTbl(5, xIdxRe) = apOuenDataTbl(5, xIdxJiten)
                    apOuenDataTmpTbl(6, xIdxRe) = apOuenDataTbl(6, xIdxJiten)
                    apOuenDataTmpTbl(7, xIdxRe) = apOuenDataTbl(7, xIdxJiten)
                    apOuenDataTmpTbl(8, xIdxRe) = apOuenDataTbl(8, xIdxJiten)
                    xIdxRe = xIdxRe + 1
                Else
                    apOuenDataTmpTbl(8, xIdxRe) = apOuenDataTbl(8, xIdxJiten)
                End If
            Next
            Redim apOuenDataTbl(8, xJitenCnt -1)
            For xIdxJiten = 0 To xJitenCnt - 1
                apOuenDataTbl(0, xIdxJiten) = apOuenDataTmpTbl(0, xIdxJiten)
                apOuenDataTbl(1, xIdxJiten) = apOuenDataTmpTbl(1, xIdxJiten)
                apOuenDataTbl(2, xIdxJiten) = apOuenDataTmpTbl(2, xIdxJiten)
                apOuenDataTbl(3, xIdxJiten) = apOuenDataTmpTbl(3, xIdxJiten)
                apOuenDataTbl(4, xIdxJiten) = apOuenDataTmpTbl(4, xIdxJiten)
                apOuenDataTbl(5, xIdxJiten) = apOuenDataTmpTbl(5, xIdxJiten)
                apOuenDataTbl(6, xIdxJiten) = apOuenDataTmpTbl(6, xIdxJiten)
                apOuenDataTbl(7, xIdxJiten) = apOuenDataTmpTbl(7, xIdxJiten)
                apOuenDataTbl(8, xIdxJiten) = apOuenDataTmpTbl(8, xIdxJiten)
            Next
            apOuenDataCnt = xJitenCnt
        End If
            
        '画面制御
            '応援入力初期化
            If Trim(CStr(Request("RowIndex"))) = "" Then
                apRowIndexOuen = 0
                '交通費支払元
                Redim apKotuhiSiharaimoto(0, 0)
                apKotuhiSiharaimoto(0, 0) = apJitenDataTbl(5, 0)
            Else
                '応援入力明細変更時、最新明細行数取得
                apRowIndexOuen	= CLng(Trim(CStr(Request("RowIndexOuen"))))
                Redim apKotuhiSiharaimoto(0, CLng(Trim(CStr(Request("RowIndex")))) -1)

                '自店交通費のみ更新された応援データ
                If Trim(CStr(Request("JitenKotuhiFlg"))) = "1" Then
	                xJitenKotuhi= CStr(Trim(CStr(Request("JitenKotuhi"))))
	                xJitenKotuhiBefore= CStr(Trim(CStr(Request("JitenKotuhiBefore"))))
                    If xJitenKotuhi <> "" And xJitenKotuhiBefore <> "" Then
                        If xJitenKotuhi <> xJitenKotuhiBefore Then
                            If apOuenDataTbl(0, 0) = "0" Then
                                apOuenDataCnt = 0
                            End If
                        End If
                    End If
                End if
            End If

            'クリアボタンが押された場合、POST値を優先する
            If Trim(CStr(Request("ClearOnOff"))) = "1" Then
                '応援入力明細行数取得
                apRowIndexOuen	= CLng(Trim(CStr(Request("RowIndexOuen"))))
                Redim apKotuhiSiharaimoto(0, apRowIndexOuen -1)
                apOuenDataCnt = 0
                Erase apOuenDataTbl 
                apClearOnOff = 1
            End If

            '交通費支払元の取得(応援先店舗所属判定結果で値を変更)
        	xTenpoCd = Split(CStr(Trim(CStr(Request("TenpoCd")))), CStr(vbTab))
            For xGyo = 0 To apRowIndexOuen -1

                '選択店舗の交通費支払元をセット
                If apJyugyoinDataCnt = 0 Then
                    '従業員が全店舗応援可能
                    If xTenpoCd(xGyo) = apShainTenpoCd Then
                        '選択店舗が所属店舗の場合、応援元に固定
                        apKotuhiSiharaimoto(0, xGyo) = 0
                    Else
                        '選択店舗が所属店舗以外の場合、マスタ値をセット
                        apKotuhiSiharaimoto(0, xGyo) = apJitenDataTbl(5, 0)
                    End If
                Else
                    '従業員が指定店舗応援可能
                    If xTenpoCd(xGyo) = apShainTenpoCd Then
                        '選択店舗が所属店舗の場合、応援元に固定
                        apKotuhiSiharaimoto(0, xGyo)  = 0
                    Else
                        If xTenpoCd(xGyo) = 0 Then
                            apKotuhiSiharaimoto(0, xGyo)  = 0 
                        Else
                            '選択店舗が所属店舗以外の場合、個別設定しているマスタ値をセット
                            For xIdxOuen = 0 To apJyugyoinDataCnt - 1
                                If CStr(xTenpoCd(xGyo)) = CStr(apJyugyoinDataTbl(2, xIdxOuen)) Then
                                    apKotuhiSiharaimoto(0, xGyo)  = apJyugyoinDataTbl(4, xIdxOuen)
                                End If
                            Next
                        End If
                    End If
                End If

            Next

            '応援入力明細行がある場合、その他項目をセット
            If apRowIndexOuen > 0 Then
                'POST値を取得
                apRowIndexOuen	= CLng(Trim(CStr(Request("RowIndexOuen"))))
                apJitenDataTbl(2, 0) = Trim(CStr(Request("JitenKotuhi")))
                apJitenDataTbl(3, 0) = Trim(CStr(Request("JitenKotuhi")))
	            xJitenKotuhi= CStr(Trim(CStr(Request("JitenKotuhi"))))
	            xJitenKotuhiBefore= CStr(Trim(CStr(Request("JitenKotuhiBefore"))))
                If xJitenKotuhi <> xJitenKotuhiBefore Then
                    apKintaiDataTbl(0 ,0) = xJitenKotuhi
                End If
        	    xTenpoCd = Split(CStr(Trim(CStr(Request("TenpoCd")))), CStr(vbTab))
        		xBusyoCd = Split(CStr(Trim(CStr(Request("BushoCd")))), CStr(vbTab))
		        xStart = Split(CStr(Trim(CStr(Request("Start")))), CStr(vbTab))
		        xEnd = Split(CStr(Trim(CStr(Request("End")))), CStr(vbTab))
        		xMoney = Split(CStr(Trim(CStr(Request("Money")))), CStr(vbTab))
        		xShiharai = Split(Trim(CStr(Request("Shiharai"))), vbTab)
        	    xTenpoCdBefore = Split(Trim(CStr(Request("TenpoCdBefore"))), vbTab)
        	    xMoneyBefore = Split(Trim(CStr(Request("MoneyBefore"))), vbTab)
                Redim apSelTenpoOuenData(7, apRowIndexOuen -1)

                '応援入力明細行分、値設定
                For xGyo = 0 To apRowIndexOuen - 1
                    '応援先店舗
                    apSelTenpoOuenData(0, xGyo) = xTenpoCd(xGyo) 
                    '応援ﾃﾞｰﾀがある場合、選択店舗をセット 
                    If apOuenDataCnt > 0 Then
                        If apOuenDataCnt > xGyo Then
                            apOuenDataTbl(0, xGyo) = xTenpoCd(xGyo)  
                        End If
                    End If
                    '応援先部署
                    apSelTenpoOuenData(7, xGyo) = xBusyoCd(xGyo)  
                    '開始時刻
                    If Ubound(xStart) > -1 Then
                        apSelTenpoOuenData(3, xGyo) = CStr(xStart(xGyo))
                    End If
                    '終了時刻
                    If Ubound(xEnd) > -1 Then
                        apSelTenpoOuenData(4, xGyo) = CStr(xEnd(xGyo))
                    End If
                    '応援交通費
	                For xIdxTenpo = 0 To apTenpoDataCnt - 1
                        '応援先店舗情報から選択応援先店舗の応援交通費を取得
                        If xTenpoCd(xGyo) = CStr(apTenpoDataTbl(0, xIdxTenpo)) Then
                            '応援先店舗が切り替わった場合、再取得し、同じならば保持値のまま
                            If xTenpoCdBefore(xGyo) <> xTenpoCd(xGyo) Then
                                apSelTenpoOuenData(1, xGyo) = apTenpoDataTbl(2, xIdxTenpo)
                            Else
                                apSelTenpoOuenData(1, xGyo) = xMoney(xGyo)
                            End If
                        End if
                    Next
                    '交通費支払元
	                For xIdxTenpo = 0 To apTenpoDataCnt - 1
                        '応援先店舗情報から選択応援先店舗の応援交通費を取得
                        If xTenpoCd(xGyo) = CStr(apTenpoDataTbl(0, xIdxTenpo)) Then
                            '応援先店舗が切り替わった場合、再取得し、同じならば保持値のまま
                            If xTenpoCdBefore(xGyo) <> xTenpoCd(xGyo) Then
                                '従業員が指定店舗応援可能
                                If xTenpoCd(xGyo) <> apShainTenpoCd Then
                                    apKotuhiSiharaimoto(0, xGyo) = apTenpoDataTbl(3, xIdxTenpo)
                                Else
                                    apKotuhiSiharaimoto(0, xGyo) = 0
                                End If
                            Else
                                apKotuhiSiharaimoto(0, xGyo) = xShiharai(xGyo)
                            End If
                        End if
                    Next
                    '応援ﾃﾞｰﾀがある場合
                    If apOuenDataCnt > 0 And apOuenDataCnt = apRowIndexOuen Then
                        '応援先店舗CD変更無し
                        If xTenpoCdBefore(xGyo) = xTenpoCd(xGyo) Then
                            apOuenDataTbl(4, xGyo) = xMoney(xGyo)
                            '従業員が指定店舗応援可能
                            If xTenpoCd(xGyo) <> apShainTenpoCd Then
                                apOuenDataTbl(5, xGyo) = xShiharai(xGyo)
                            Else
                                apOuenDataTbl(5, xGyo) = 0
                            End If
                        Else
                            '応援先店舗CD変更有り⇒マスタから再取得
        	                For xIdxTenpo = 0 To apTenpoDataCnt - 1
                                If xTenpoCd(xGyo) = CStr(apTenpoDataTbl(0, xIdxTenpo)) Then
                                    apOuenDataTbl(4, xGyo) = apTenpoDataTbl(2, xIdxTenpo)
                                    '従業員が指定店舗応援可能
                                    If xTenpoCd(xGyo) <> apShainTenpoCd Then
                                        apOuenDataTbl(5, xGyo) = apTenpoDataTbl(3, xIdxTenpo)
                                    Else
                                        apOuenDataTbl(5, xGyo) = 0
                                    End If
                                End If
                            Next 
                        End If
                    Else
                        '応援先店舗CD変更無し
                        If apOuenDataCnt > 0 And xGyo < apOuenDataCnt Then
                            If xTenpoCdBefore(xGyo) = xTenpoCd(xGyo) Then
                                apOuenDataTbl(4, xGyo) = xMoney(xGyo)
                                '従業員が指定店舗応援可能
                                If xTenpoCd(xGyo) <> apShainTenpoCd Then
                                    apOuenDataTbl(5, xGyo) = xShiharai(xGyo)
                                Else
                                    apOuenDataTbl(5, xGyo) = 0
                                End If
                            End If
                        End If
                    End If
                Next
            End If

		'結果表示
			Call asMakeHtml()
		End If
	
	End If
End Sub

Function afGetJitenData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　　  : Function afGetJitenData
'*  機能概要　　  : 自店交通費項目情報取得処理
'*	引数		  : ByRef rListTbl：ﾃﾞｰﾀ配列(OUT)
'*	引数		  : ByRef rListCnt：ﾃﾞｰﾀ数  (OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.6.8 新規作成 by 田中
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode

	afGetJitenData = False

	xSql = ""
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & "        M_社員.交通費区分 "
	xSql = xSql & "      , WB_勤怠データ更新F.出勤ﾌﾗｸﾞ "
	xSql = xSql & "      , ISNULL(WB_勤怠データ更新F.社員交通費, 0) 社員交通費 "
	xSql = xSql & "      , ISNULL(WB_勤怠データ更新F.自店交通費, 0) 自店交通費 "
	xSql = xSql & "      , WB_勤怠データ更新F.交通費加算区分 "
	xSql = xSql & "      , VM_従業員別応援先店舗.交通費支払元 "
	xSql = xSql & " FROM WB_勤怠データ更新F WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN M_社員 WITH(NOLOCK)"
	xSql = xSql & "   ON WB_勤怠データ更新F.企業CD = M_社員.企業CD "
	xSql = xSql & "  AND WB_勤怠データ更新F.社員CD = M_社員.社員CD "
	xSql = xSql & " LEFT JOIN VM_従業員別応援先店舗 WITH(NOLOCK)"
	xSql = xSql & "   ON WB_勤怠データ更新F.企業CD = VM_従業員別応援先店舗.企業CD "
	xSql = xSql & "  AND WB_勤怠データ更新F.社員CD = VM_従業員別応援先店舗.社員CD "
	xSql = xSql & " WHERE WB_勤怠データ更新F.SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "   AND WB_勤怠データ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "   AND WB_勤怠データ更新F.企業CD = " & apKigyoCd
	xSql = xSql & "   AND WB_勤怠データ更新F.社員CD = " & apsSyainCd
	xSql = xSql & "   AND WB_勤怠データ更新F.年月日 = '" & apYMD & "'"

    If cfConnectDatabase = False Then	
	    apintMsgCd = P_CON_ERROR_RETRY
	    Exit Function
    End If	

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "afGetJitenData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintMsgCd = 5
        Call cfCloseDatabase
		Exit function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Call cfCloseDatabase
        Exit Function
    End Select

    Call cfCloseDatabase

	afGetJitenData = True

End Function

Function afGetJyugyoinData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetJyugyoinData
'*	機能概要		: 従業員別応援先店舗マスタデータ取得処理
'*	引数			: ByRef rListCount：従業員別応援先店舗データ数(OUT)
'*					: ByRef rListTbl  ：従業員別応援先店舗データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 
'*	更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*	                : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode
	
	afGetJyugyoinData = False
	
    xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  0 AS 企業CD "
	xSql = xSql & ", 0 AS 社員CD "
	xSql = xSql & ", 0 AS 応援先店舗CD "
	xSql = xSql & ", 0 AS 応援交通費 "
	xSql = xSql & ", 0 AS 交通費支払元 "
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT"
	xSql = xSql & "  M_従業員別応援先店舗.企業CD "
	xSql = xSql & ", M_従業員別応援先店舗.社員CD "
	xSql = xSql & ", M_従業員別応援先店舗.応援先店舗CD "
	xSql = xSql & ", ISNULL(M_従業員別応援先店舗.応援交通費, 0) "
	xSql = xSql & ", M_従業員別応援先店舗.交通費支払元 "
	xSql = xSql & "  FROM M_従業員別応援先店舗 WITH(NOLOCK)"
	xSql = xSql & "  WHERE M_従業員別応援先店舗.企業CD = " & apKigyoCd
	xSql = xSql & "  AND   M_従業員別応援先店舗.社員CD = " & apsSyainCd

    If cfConnectDatabase = False Then	
	    apintMsgCd = P_CON_ERROR_RETRY
	    Exit Function
    End If	

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "afGetJyugyoinData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintMsgCd = 4
        rListCnt = 0
        Call cfCloseDatabase
		Exit function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Call cfCloseDatabase
        Exit Function
    End Select

    Call cfCloseDatabase
	
	afGetJyugyoinData = True
	
End Function

Function afGetOuenData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　　  : Function afGetOuenData
'*  機能概要　　  : 応援ﾃﾞｰﾀ取得処理
'*	引数		  : ByRef rListTbl：ﾃﾞｰﾀ配列(OUT)
'*	引数		  : ByRef rListCnt：ﾃﾞｰﾀ数  (OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*          　　  : Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode
	
	afGetOuenData = False
	
	'SQL文
	xSql = ""
	xSql = xSql & " 	 SELECT  "
	xSql = xSql & " 	     WB_勤怠データ更新F.応援先店舗CD,  "
	xSql = xSql & " 	     WB_勤怠データ更新F.応援先部署CD,  "
	xSql = xSql & " 	     WB_勤怠データ更新F.出勤時間,  "
	xSql = xSql & " 	     WB_勤怠データ更新F.退勤時間,  "
	xSql = xSql & " 	     WB_勤怠データ更新F.応援交通費,  "
	xSql = xSql & " 	     WB_勤怠データ更新F.交通費支払元, "
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
	xSql = xSql & "          CASE WHEN WB_勤怠データ更新F.応援先店舗CD = WB_勤怠データ更新F.店舗CD THEN 0 ELSE 1 END AS ﾛｸﾞｲﾝ店舗ﾌﾗｸﾞ, "
	Else
	xSql = xSql & "          0 AS ﾛｸﾞｲﾝ店舗ﾌﾗｸﾞ, "
	End If
	xSql = xSql & "          店舗名称, "
	xSql = xSql & "          ISNULL(WB_勤怠データ更新F.自店交通費, WB_勤怠データ更新F.社員交通費) AS 自店交通費 "
	xSql = xSql & " 	 FROM WB_勤怠データ更新F WITH(NOLOCK)"
	xSql = xSql & " 	 LEFT JOIN ( "
	xSql = xSql & " 	     SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " 	      WHERE 企業CD = " & apKigyoCd
	xSql = xSql & " 	     )M_店舗" 
	xSql = xSql & " 	   ON WB_勤怠データ更新F.企業CD = M_店舗.企業CD "
	xSql = xSql & " 	  AND WB_勤怠データ更新F.応援先店舗CD = M_店舗.店舗CD " 
	'==WHERE句================================================================
	xSql = xSql & " 	 WHERE  "
	xSql = xSql & " 	         WB_勤怠データ更新F.SESSIONID ='" & apSessionId & "'"
	xSql = xSql & " 	     AND WB_勤怠データ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & " 	     AND WB_勤怠データ更新F.企業CD = " & apKigyoCd
	xSql = xSql & " 	     AND WB_勤怠データ更新F.社員CD = " & apsSyainCd
	xSql = xSql & " 	     AND WB_勤怠データ更新F.年月日 = '" & apYMD & "'"	
	xSql = xSql & " 	     AND WB_勤怠データ更新F.応援ﾌﾗｸﾞ = 1 "

    If cfConnectDatabase = False Then	
	    apintMsgCd = P_CON_ERROR_RETRY
	    Exit Function
    End If	

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "afGetOuenData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Call cfCloseDatabase
        Exit Function
    End Select

    Call cfCloseDatabase
	
	afGetOuenData = True
	
End Function

Function afGetKintaiData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　　  : Function afGetKintaiData
'*  機能概要　　  : 勤怠ﾃﾞｰﾀ取得処理
'*	引数		  : ByRef rListTbl：ﾃﾞｰﾀ配列(OUT)
'*	引数		  : ByRef rListCnt：ﾃﾞｰﾀ数  (OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode
	
	afGetKintaiData = False
	
	'SQL文
	xSql = ""
	xSql = xSql & " 	 SELECT  "
	xSql = xSql & "          ISNULL(WB_勤怠データ更新F.自店交通費, 0) AS 自店交通費 "
	xSql = xSql & "         ,WB_勤怠データ更新F.対象ﾌﾗｸﾞ AS 対象ﾌﾗｸﾞ "
	xSql = xSql & " 	 FROM WB_勤怠データ更新F WITH(NOLOCK)"
	'==WHERE句================================================================
	xSql = xSql & " 	 WHERE  "
	xSql = xSql & " 	         WB_勤怠データ更新F.SESSIONID ='" & apSessionId & "'"
	xSql = xSql & " 	     AND WB_勤怠データ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & " 	     AND WB_勤怠データ更新F.企業CD = " & apKigyoCd
	xSql = xSql & " 	     AND WB_勤怠データ更新F.社員CD = " & apsSyainCd
	xSql = xSql & " 	     AND WB_勤怠データ更新F.年月日 = '" & apYMD & "'"	
	xSql = xSql & " 	     AND WB_勤怠データ更新F.応援ﾌﾗｸﾞ = 0 "

    If cfConnectDatabase = False Then	
	    apintMsgCd = P_CON_ERROR_RETRY
	    Exit Function
    End If	

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "afGetKintaiData(ouen.asp)", SESSION("PROCID"), False)
   Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Call cfCloseDatabase
        Exit Function
    End Select

    Call cfCloseDatabase
	
	afGetKintaiData = True
	
End Function

Function afGetTenpoData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　　  : Function afGetTenpoData
'*  機能概要　　  : 店舗ﾃﾞｰﾀ取得処理
'*	引数		  : ByRef rListTbl：ﾃﾞｰﾀ配列(OUT)
'*	引数		  : ByRef rListCnt：ﾃﾞｰﾀ数  (OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*          　　  : Rev 12.5.28 従業員別応援先店舗を参照するよう修正 by 西野
'*          　　  : Rev 15.6.8  応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode

	afGetTenpoData = False

	If Trim(CStr(Session("WK_ComType"))) = CON_HONBU Or (Trim(CStr(Session("WK_ComType"))) = CON_TENPO) Then

		xSql = ""
		xSql = xSql & " SELECT 0 店舗CD,'選択無し' 店舗名称,0 応援交通費,0 交通費支払元 "
		xSql = xSql & " UNION "
		'==応援先店舗のﾏｽﾀ=============================================================
		xSql = xSql & " SELECT "
		xSql = xSql & " 	M_店舗.店舗CD 店舗CD, "
		xSql = xSql & " 	M_店舗.店舗名称 店舗名称, "
		xSql = xSql & " 	ISNULL(応援先店舗.応援交通費, 0) 応援交通費, "
		xSql = xSql & " 	応援先店舗.交通費支払元 交通費支払元 "
		xSql = xSql & " FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & "    INNER JOIN VM_従業員別応援先店舗 応援先店舗 WITH(NOLOCK)"
		xSql = xSql & "            ON M_店舗.企業CD = 応援先店舗.企業CD "
		xSql = xSql & "           AND M_店舗.店舗CD = 応援先店舗.応援先店舗CD "
		xSql = xSql & " 	LEFT JOIN M_店舗詳細 WITH(NOLOCK)  "
		xSql = xSql & " 	       ON M_店舗.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & " 	LEFT JOIN M_企業修正 WITH(NOLOCK) "
		xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD "
		xSql = xSql & " WHERE M_店舗.企業CD = " & apKigyoCd
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "        THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & " 	   ELSE '9999/99/99' END)>= '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & "   AND 応援先店舗.社員CD = " & apsSyainCd
		If 	CLng(Right(Session("PROCID"),1)) = 1 Then
		xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
		xSql = xSql & "   AND M_店舗.店舗区分=0 "
		End If

        If cfConnectDatabase = False Then	
	        apintMsgCd = P_CON_ERROR_RETRY
	        Exit Function
        End If	

        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "afGetTenpoData(ouen.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
			apintMsgCd = 3
            Call cfCloseDatabase
			Exit function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
            Call cfCloseDatabase
            Exit Function
        End Select

        Call cfCloseDatabase

    Else
		
		xSql = ""
		xSql = xSql & " SELECT 0 店舗CD,'選択無し' 店舗名称, 0 応援交通費, 0 交通費支払元 "
		xSql = xSql & " UNION "
		'==応援先店舗のﾏｽﾀ=============================================================
		xSql = xSql & " SELECT "
		xSql = xSql & " 	M_店舗.店舗CD 店舗CD, "
		xSql = xSql & " 	M_店舗.店舗名称 店舗名称, "
		xSql = xSql & " 	ISNULL(応援先店舗.応援交通費, 0) 応援交通費, "
		xSql = xSql & " 	応援先店舗.交通費支払元 交通費支払元 "
		xSql = xSql & " FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & "    INNER JOIN VM_従業員別応援先店舗 応援先店舗 WITH(NOLOCK)"
		xSql = xSql & "            ON M_店舗.企業CD = 応援先店舗.企業CD "
		xSql = xSql & "           AND M_店舗.店舗CD = 応援先店舗.応援先店舗CD "
		xSql = xSql & "           AND 応援先店舗.応援先店舗CD = " & apTenpoCd 
		xSql = xSql & " 	LEFT JOIN M_店舗詳細 WITH(NOLOCK)  "
		xSql = xSql & " 	       ON M_店舗.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "           AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & " 	LEFT JOIN M_企業修正 WITH(NOLOCK) "
		xSql = xSql & "            ON M_店舗.企業CD = M_企業修正.企業CD "
		xSql = xSql & " WHERE M_店舗.企業CD = " & apKigyoCd
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "        THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & " 	   ELSE '9999/99/99' END)>= '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & "   AND 応援先店舗.社員CD = " & apsSyainCd
		xSql = xSql & " ORDER BY 店舗CD "

        If cfConnectDatabase = False Then	
	        apintMsgCd = P_CON_ERROR_RETRY
	        Exit Function
        End If	

        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "afGetTenpoData(ouen.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
			apintMsgCd = 3
            Call cfCloseDatabase
			Exit function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
            Call cfCloseDatabase
            Exit Function
        End Select

        Call cfCloseDatabase
    End If

	afGetTenpoData = True
	
End Function

Function afGetBusyoData(ByRef rListTbl())
'************************************************************************
'*  関数名　　　  : Function afGetBusyoData
'*  機能概要　　  : 部署ﾃﾞｰﾀ取得処理
'*	引数		  : ByRef rListTbl：ﾃﾞｰﾀ配列(OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*	              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode

	afGetBusyoData = False

	xSql = ""
	xSql = xSql & " SELECT 0, "
	xSql = xSql & "        '選択無し' "
	xSql = xSql & " UNION ALL "
	xSql = xSql & " SELECT 部署CD, "
	xSql = xSql & "        部署名称  "
	xSql = xSql & "   FROM M_部署 WITH(NOLOCK) "
	xSql = xSql & "  WHERE 企業CD =" & apKigyoCd

    If cfConnectDatabase = False Then	
	    apintMsgCd = P_CON_ERROR_RETRY
	    Exit Function
    End If	

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, rListTbl, "afGetBusyoData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintMsgCd = 4
        Call cfCloseDatabase
		Exit function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Call cfCloseDatabase
        Exit Function
    End Select

    Call cfCloseDatabase

	afGetBusyoData = True
	
End Function

Function afGetTenpoBusyoData(ByVal vTenpoCd, ByRef rListTbl())
'************************************************************************
'*  関数名　　　  : Function afGetBusyoData
'*  機能概要　　  : 店舗部署ﾃﾞｰﾀ取得処理
'*	　　		  : ByVal vTenpoCd      ：店舗表示順(IN)
'*	引数		  : ByRef rListTbl      ：ﾃﾞｰﾀ配列(OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 新規作成 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xarrData()
Dim xBushoTenpoCd
Dim xintFlagManageBusho
Dim xIdx
Dim xTenpoCD
Dim xResultCode             '関数戻り値

	afGetTenpoBusyoData = False

    '部署管理単位＝1である店舗が企業内にない場合、店舗の連動を行わない
    If apblnOnlyKigyoBusho = "0" Then
        vTenpoCd = "0"
    End If

    '選択無しの場合は、全部署CDを表示する
    If CLng(vTenpoCd) = 0 Then
	    If Not(afGetBusyoData(rListTbl)) Then
		    Call asSub_MessageHtml(P_CON_TITLE,apintMsgCd,"")
	    End If
        afGetTenpoBusyoData = True
    End If

    '店舗部署設定取得
    xSql = ""
	xSql = "SELECT"
    xSql = xSql &  "      ISNULL([VM_店舗別勤怠設定].[部署管理単位], 0)"
	xSql = xSql & " FROM  [VM_店舗別勤怠設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE"
	xSql = xSql & "       [VM_店舗別勤怠設定].[企業CD] = " & apKigyoCd
	xSql = xSql & "   AND [VM_店舗別勤怠設定].[店舗CD] = " & vTenpoCd

    If cfConnectDatabase = False Then	
	    apintMsgCd = P_CON_ERROR_RETRY
	    Exit Function
    End If	
	
    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xintFlagManageBusho, "afGetBusyoData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintMsgCd = 4
        Call cfCloseDatabase
		Exit function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Call cfCloseDatabase
        Exit Function
    End Select

    Call cfCloseDatabase
    
    '部署管理単位が"0"(企業単位)
    If CLng(xintFlagManageBusho) = 0 Then
	    xSql = ""
	    xSql = xSql & " SELECT 0 "
	    xSql = xSql & "       ,'選択無し' "
	    xSql = xSql & " UNION ALL "
	    xSql = xSql & " SELECT 部署CD, "
	    xSql = xSql & "        部署名称  "
	    xSql = xSql & "   FROM M_部署 WITH(NOLOCK)"
	    xSql = xSql & "  WHERE 企業CD =" & apKigyoCd
    Else
	    xSql = ""
	    xSql = xSql & " SELECT 0 AS 部署CD "
	    xSql = xSql & "       ,'選択無し' "
	    xSql = xSql & "       ,0 AS 部署表示順 "
	    xSql = xSql & " UNION ALL "
	    xSql = xSql & " SELECT M_部署.部署CD AS 部署CD "
	    xSql = xSql & "       ,M_部署.部署名称  "
	    xSql = xSql & "       ,WK_店舗部署設定.部署表示順 AS 部署表示順 "
	    xSql = xSql & "   FROM M_部署 WITH(NOLOCK)"
        xSql = xSql & "   LEFT JOIN"
        xSql = xSql & "     ("
        xSql = xSql & "       SELECT"
        xSql = xSql & "          MIN(部署表示順) AS 部署表示順"
        xSql = xSql & "         ,企業CD"
        xSql = xSql & "         ,部署CD"
        xSql = xSql & "     ,店舗CD"
        xSql = xSql & "       FROM M_店舗部署設定 WITH(NOLOCK)"
	    xSql = xSql & "      WHERE M_店舗部署設定.企業CD =" & apKigyoCd
	    xSql = xSql & "        AND M_店舗部署設定.店舗CD =" & vTenpoCd
        xSql = xSql & "      GROUP BY"
        xSql = xSql & "          企業CD"
        xSql = xSql & "         ,部署CD"
        xSql = xSql & "     ,店舗CD"
        xSql = xSql & "     ) WK_店舗部署設定"
        xSql = xSql & "    ON WK_店舗部署設定.企業CD = M_部署.企業CD"
        xSql = xSql & "   AND WK_店舗部署設定.部署CD = M_部署.部署CD"
	    xSql = xSql & "   WHERE M_部署.企業CD =" & apKigyoCd
        If CLng(vTenpoCd) <> "0" Then
            xSql = xSql & " AND WK_店舗部署設定.部署表示順 IS NOT NULL"
        End If
	    xSql = xSql & "   ORDER BY 部署表示順,部署CD"
    End If

    If cfConnectDatabase = False Then	
	    apintMsgCd = P_CON_ERROR_RETRY
	    Exit Function
    End If	

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, rListTbl, "afGetBusyoData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintMsgCd = 4
        Call cfCloseDatabase
		Exit function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Call cfCloseDatabase
        Exit Function
    End Select

    Call cfCloseDatabase

	afGetTenpoBusyoData = True
	
End Function

Function afDeleteOuenData()
'************************************************************************
'*  関数名　　　  : Function afDeleteOuenData
'*  機能概要　　  : 応援ﾃﾞｰﾀ仮削除処理
'*	引数		  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt
	
	afDeleteOuenData = False
	
	xSql = ""
	xSql = xSql & " DELETE FROM WB_勤怠データ更新F "
	xSql = xSql & " WHERE SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "   AND 企業CD = " & apKigyoCd
	xSql = xSql & "   AND 社員CD = " & apsSyainCd
	xSql = xSql & "   AND 年月日 = '" & apYMD & "'"
	xSql = xSql & "   AND 応援ﾌﾗｸﾞ =1 "
	
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afDeleteOuenData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select
	
	afDeleteOuenData = True
	
End Function 

Function afInsertOuenData(ByVal vTenpoCd, ByVal vBusyoCd,ByVal vStart,ByVal vEnd,ByVal vMoney,ByVal vShiharai,ByVal vJitenKotuhi,ByVal vKotuhiKasanKubun,Byref vCnt)
'************************************************************************
'*  関数名　　　  : Function afInsertOuenData
'*  機能概要　　  : 応援ﾃﾞｰﾀ仮登録処理
'*  引数　　　　  : ByVal vTenpoCd  応援先店舗CD(IN)
'*      　　　　  : ByVal vBusyoCd  応援先部署CD(IN)
'*      　　　　  : ByVal vStart    開始時間(IN)
'*      　　　　  : ByVal vEnd      終了時間(IN)
'*      　　　　  : ByVal vMoney    交通費(IN)
'*      　　　　  : ByVal vShiharai 支払元(IN)
'*      　　　　  : ByVal vJitenKotuhi 自店交通費(IN)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*                : Rev 15.5.22 未締なのに締済みとなってしまうバグ対応 by 高木
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*	              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode

	afInsertOuenData = False

	xSql = ""
	xSql = xSql & " INSERT INTO WB_勤怠データ更新F "
	xSql = xSql & "		( "	
	xSql = xSql & "      SESSIONID, "
	xSql = xSql & "      作成日時, "
	xSql = xSql & "      対象ﾌﾗｸﾞ, "
	xSql = xSql & "      応援ﾌﾗｸﾞ, "
	xSql = xSql & "      企業CD, "
	xSql = xSql & "      社員CD, "
	xSql = xSql & "      社員区分, "
	xSql = xSql & "      氏名, "
	xSql = xSql & "      年月日, "
	xSql = xSql & "      出勤時間, "
	xSql = xSql & "      退勤時間, "
	xSql = xSql & "      応援区分, "
	xSql = xSql & "      応援先店舗CD, "
	xSql = xSql & "      応援先部署CD, "
	xSql = xSql & "      応援先業態CD, "
	xSql = xSql & "      応援先FCｵｰﾅｰ企業CD, "
	xSql = xSql & "      応援交通費, "
	xSql = xSql & "      交通費支払元, "
	xSql = xSql & "      交通費区分, "
	xSql = xSql & "      社員交通費, "
	xSql = xSql & "      自店交通費, "
    xSql = xSql & "      交通費加算区分, "
	xSql = xSql & "      修正ﾌﾗｸﾞ, "
	xSql = xSql & "      ﾕｰｻﾞID "
	xSql = xSql & "		) "
	xSql = xSql & " SELECT  "
	xSql = xSql & "      '" & apSessionId & "' AS SESSIONID, "
	xSql = xSql & "      '" & apCreateDate & "' AS 作成日時, "
	xSql = xSql & "      1 AS 対象ﾌﾗｸﾞ, "
	xSql = xSql & "      1 AS 応援ﾌﾗｸﾞ, "
	xSql = xSql & "      M_社員.企業CD, "
	xSql = xSql & "      M_社員.社員CD, "
	xSql = xSql & "      M_社員.社員区分, "
	xSql = xSql & "      M_社員.氏名, "
	xSql = xSql & "      '" & apYMD & "' AS 年月日, "
	xSql = xSql & "      '" & vStart & "' AS 出勤時間, "
	xSql = xSql & "      '" & vEnd & "' AS 退勤時間, "
	xSql = xSql & "      M_社員.応援区分, "
	xSql = xSql & "      " & vTenpoCd & " AS 応援先店舗CD, "
	xSql = xSql & "      " & vBusyoCd & " AS 応援先部署CD, "
	xSql = xSql & "      応援先情報.業態CD, "
	xSql = xSql & "      応援先情報.FCｵｰﾅｰ企業CD, "
	xSql = xSql & "      " & vMoney & " AS 応援交通費, "
	xSql = xSql & "      " & vShiharai & " AS 交通費支払元, "
	xSql = xSql & "      M_社員.交通費区分, "
	xSql = xSql & "      M_社員.交通費 AS 社員交通費, "
	xSql = xSql & "      " & vJitenKotuhi & " AS 自店交通費, "
	xSql = xSql & "      " & vKotuhiKasanKubun & " AS 交通費加算区分, "
	xSql = xSql & "      0 AS 修正ﾌﾗｸﾞ, "
	xSql = xSql & "        '" & Session("LOGONID") & "' AS ﾕｰｻﾞID "
	xSql = xSql & "   FROM M_社員 WITH(NOLOCK)"
	xSql = xSql & "   LEFT JOIN (SELECT 企業CD,業態CD,FCｵｰﾅｰ企業CD  "
	xSql = xSql & "                FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & "               WHERE 企業CD = " & apKigyoCd
	xSql = xSql & "                 AND 店舗CD = " & vTenpoCd
	xSql = xSql & "              )応援先情報 "
	xSql = xSql & "          ON M_社員.企業CD = 応援先情報.企業CD "
	xSql = xSql & "   LEFT JOIN M_勤怠基本 WITH(NOLOCK)"
	xSql = xSql & "          ON M_社員.企業CD = M_勤怠基本.企業CD "
	xSql = xSql & "  WHERE M_社員.企業CD = " & apKigyoCd
	xSql = xSql & "    AND M_社員.社員CD = " & apsSyainCd
	
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, vCnt, "afInsertOuenData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select

	afInsertOuenData = True
	
End Function

Function afUpdateKintaiData(ByVal vJitenKotuhi)
'************************************************************************
'*  関数名　　　  : Function afUpdateKintaiData
'*  機能概要　　  : 勤怠ﾃﾞｰﾀ自店交通費更新処理
'*	引数		  : ByVal vJitenKotuhi 自店交通費(IN)
'*      　　　　  : ByVal vCnt 件数(OUT)
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xResultCode
Dim xResultCnt
	
	afUpdateKintaiData = False
	
	xSql = ""
	xSql = xSql & " UPDATE WB_勤怠データ更新F "
	xSql = xSql & " SET	対象ﾌﾗｸﾞ = 1, "
	xSql = xSql & "     自店交通費 = " & vJitenKotuhi
	xSql = xSql & " WHERE SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "   AND 企業CD = " & apKigyoCd
	xSql = xSql & "   AND 社員CD = " & apsSyainCd
	xSql = xSql & "   AND 年月日 = '" & apYMD & "'"
	xSql = xSql & "   AND 応援ﾌﾗｸﾞ = 0 "

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afInsertOuenData(ouen.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select
	
	afUpdateKintaiData = True
	
End Function 

%>

<%
Sub asMakeHtml()
'************************************************************************
'*  関数名　　　  : Sub asCreateConvertSubHtml
'*  機能概要　　  : 応援入力画面表示
'*	引数		  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*                : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx           '応援ﾃﾞｰﾀ用ｲﾝﾃﾞｯｸｽ
Dim xDataCnt       '応援ﾃﾞｰﾀ数
Dim xTenpoIdx      '店舗ﾙｰﾌﾟ用ｲﾝﾃﾞｯｸｽ 
Dim xExistFlg      '店舗存在ﾌﾗｸﾞ(閉店店舗でSELECTの中にない店舗の場合は追加)
Dim xBusyoIdx      '部署ﾙｰﾌﾟ用ｲﾝﾃﾞｯｸｽ
Dim xControl1      '入力制御
Dim xControl2
Dim xControlStyle 
Dim xCompBushoCd   '部署CD比較用(店舗「選択無し」の場合は、0を編集して入れる

Dim xOuenBusyoDataTbl()	    '部署M(店舗ごと)
Dim xRowOuenBusyoDataTbl()	'部署M(店舗ごと・応援データ行数が複数存在する場合)

	If apOuenDataCnt > 0 Then
		xDataCnt = apOuenDataCnt
	Else
		xDataCnt = 0
	End If
%>
<form name="frmOuenNyuryoku">
	<div id="div_convert_sub_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">応援入力</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
	<table width="780px" class="tbl_radius tbl_shadow" style="margin-left:12px; margin-right: 20px;">
        <%If apJitenDataCnt > 0 Then %>
            <%If apJitenDataTbl(0, 0)="1" Or apJitenDataTbl(0, 0)="2" Then %>
				<tr>
					<td width="120px" class="cell_header cell_center" nowrap>自店交通費</td>
					<td width="120px" class="cell_field cell_right" nowrap>
						<%If apControl = "0" Then%>
						    <%If apJitenDataTbl(1, 0) = "1" Then%>
					            <input type ="text" id="txtJitenKotuhi" name="txtJitenKotuhi" class="txtNum10 txtJitenKotuhi" maxlength="5" onchange="asOnblurJitenTravelCost(<%=xIdx%>)"
							            value="<%=cfFormatCommaNumber(apKintaiDataTbl(0, 0), 0)%>">
                                <input type="hidden" id="hidJitenKotuhi" name="hidJitenKotuhi" value="<%=apKintaiDataTbl(0, 0)%>" />
                            <%Else%>
					            <input type ="text" id="txtJitenKotuhi" name="txtJitenKotuhi" class="txtNum10 txtJitenKotuhi" maxlength="5" onchange="asOnblurJitenTravelCost(<%=xIdx%>)"
							            value="<%=cfFormatCommaNumber(apJitenDataTbl(3, 0), 0)%>">
                                <input type="hidden" id="hidJitenKotuhi" name="hidJitenKotuhi" value="<%=apJitenDataTbl(3, 0)%>" />
                            <%End If%>
                        <%Else%>
                            <label><%=cfFormatCommaNumber(apJitenDataTbl(3, 0), 0)%></label>
                            <input type="hidden" id="hidJitenKotuhi" name="hidJitenKotuhi" value="<%=apJitenDataTbl(3, 0)%>" />
                        <%End If%>
                        <span><%=P_CON_YEN %></span>
					</td>
				</tr>
                <input type="hidden" id="hidJitenKotuhiFlg" name="hidJitenKotuhiFlg" value="1" />
                <input type="hidden" id="hidKotsuhiKubun" name="hidKotsuhiKubun" value="<%=apJitenDataTbl(0, 0) %>"/>
            <%Else%>
                <input type="hidden" id="hidJitenKotuhi" name="hidJitenKotuhi" value="0" />
                <input type="hidden" id="hidKotsuhiKubun" name="hidKotsuhiKubun" value=""/>
            <%End If %>
        <%End If %>
				<tr>
					<td width="120px" class="cell_header cell_center" nowrap>応援先店舗名</td>
					<td width="120px" class="cell_header cell_center" nowrap>応援先部署名</td>
					<td width="60px" class="cell_header cell_center" nowrap>開始時刻</td>
					<td width="60px" class="cell_header cell_center" nowrap>終了時刻</td>
					<td class="cell_header cell_center">応援交通費</td>
					<td width="60px" class="cell_header cell_center">ｸﾘｱ</td>
				</tr>

		<tbody id="tbodyOuen">
		<%If apOuenDataCnt > 0 Then%>
				<%For xIdx = 0 To Ubound(apOuenDataTbl,2)
				
					'入力制御
					If apControl = "1" Then
						xControl1 = "hidden"
						xControl2 = "disabled"
						xControlStyle= ""
					Else
						xControl1  = "text"
						xControl2  = ""
						xControlStyle="display:none"
					End If
					xExistFlg = 0
	                '部署ﾏｽﾀの取得
	                If Not(afGetTenpoBusyoData(apOuenDataTbl(0,xIdx), xOuenBusyoDataTbl)) Then
                        Exit Sub
	                End If
			        %>
					<tr>
					<!-- 応援先店舗 -->
						<td width="120px" class="cell_field" nowrap>
							<select id="selTenpo_<%=xIdx%>" name="selTenpo_<%=xIdx%>" style="width:100%" <%=xControl2%> onchange="asOnChangeOuenTenpo();">
								<%For xTenpoIdx = 0 To Ubound(apTenpoDataTbl,2)%>
									<option value="<%=apTenpoDataTbl(0,xTenpoIdx)%>" 
									<%If CLng(apTenpoDataTbl(0,xTenpoIdx))=CLng(apOuenDataTbl(0,xIdx)) Then
										 Response.Write("selected")
										 xExistFlg = 1
									  End If%>><%=apTenpoDataTbl(1,xTenpoIdx)%></option>
								<%Next%>
								<%If xExistFlg <> 1 Then%>
									<option value="<%=apOuenDataTbl(0,xIdx)%>" selected><%=apOuenDataTbl(7,xIdx)%></option>
								<%End If%>
							</select>
                            <input type="hidden" id="hidTenpoCdBefore_<%=xIdx%>" name="hidTenpoCdBefore_<%=xIdx%>" value="<%=apOuenDataTbl(0,xIdx)%>" />
						</td>
					<!-- 応援先部署 -->
                        <%
                        xCompBushoCd = "0"
                        If CLng(apOuenDataTbl(0,xIdx)) <> 0 Then
                            xCompBushoCd = apOuenDataTbl(1,xIdx)
                        End If
                         %>
						<td width="120px" class="cell_field" nowrap>
							<select id="selBusho_<%=xIdx%>" name="selBusho_<%=xIdx%>" style="width:100%" <%=xControl2%>>
								<%For xBusyoIdx = 0 To Ubound(xOuenBusyoDataTbl,2)%>
									<option value="<%=xOuenBusyoDataTbl(0,xBusyoIdx)%>" <%If CLng(xOuenBusyoDataTbl(0,xBusyoIdx))=CLng(xCompBushoCd) Then Response.Write("selected") End If%>><%=xOuenBusyoDataTbl(1,xBusyoIdx)%></option>
								<%Next%>
							</select>
						</td>
					<!-- 開始時間 -->
						<td width="60px" class="cell_field cell_center">
						    <div   style="<%=xControlStyle%>"><%=apOuenDataTbl(2,xIdx)%></div>
							<input type ="<%=xControl1%>" id="txtStart_<%=xIdx%>" name="txtStart" class="txtNum5 txt_left txtStart" maxlength="5" 
							       onblur="cfValidateIsTime2(this,<%=apRndSyukkin%>,<%=KIRIAGE%>)" value="<%=apOuenDataTbl(2,xIdx)%>"/>
						</td>
					<!-- 終了時間 -->
						<td width="60px" class="cell_field cell_center">
							<div   style="<%=xControlStyle%>"><%=apOuenDataTbl(3,xIdx)%></div>
							<input type ="<%=xControl1%>" id="txtEnd_<%=xIdx%>" name="txtEnd" class="txtNum5 txt_left txtEnd" maxlength="5" 
							       onblur="cfValidateIsTime2(this,<%=apRndTaikin%>,<%=KIRISUTE%>)" value="<%=apOuenDataTbl(3,xIdx)%>"/>
						</td>
					<!-- 交通費 -->
						<td class="cell_field cell_right" nowrap>
						    <%If apControl = "0" Then%>
								<input type ="text" id="txtMoney_<%=xIdx%>" name="txtMoney" class="txtNum10 txtMoney" maxlength="5" 
								       onchange="asOnblurTravelCost(<%=xIdx%>)" 
								       value="<%=cfFormatCommaNumber(apOuenDataTbl(4,xIdx), 0)%>">
                                <label><%=P_CON_YEN %>　<%=P_CON_KOTUHIFUTAN %></label>
								<input type="radio" value="0" id="rdoShiharai0_<%=xIdx%>" name="rdoShiharai_<%=xIdx%>" onclick="hidrdoShiharai_<%=xIdx%>.value=this.value;" <%If CLng(apOuenDataTbl(5,xIdx)) = 0 Then%>checked<%End If%> /><label for="rdoShiharai0_<%=xIdx%>">応援元</label>
								<input type="radio" value="1" id="rdoShiharai1_<%=xIdx%>" name="rdoShiharai_<%=xIdx%>" onclick="hidrdoShiharai_<%=xIdx%>.value=this.value;" <%If CLng(apOuenDataTbl(5,xIdx)) = 1 Then%>checked<%End If%> /><label for="rdoShiharai1_<%=xIdx%>">応援先</label>
								<input type="hidden" id="hidrdoShiharai_<%=xIdx%>" class="hidrdoShiharai_<%=xIdx%>" name="hidrdoShiharai_<%=xIdx%>" value="<%=apOuenDataTbl(5,xIdx)%>">					
        						<input type="hidden" id="hidMoneyBefore_<%=xIdx%>" class="hidMoneyBefore_<%=xIdx%>" name="hidMoneyBefore_<%=xIdx%>" value="<%=apOuenDataTbl(6,xIdx)%>" />					
							<%Else%>
								<%=cfFormatCommaNumber(apOuenDataTbl(4,xIdx), 0)%>
                                <label><%=P_CON_YEN %>　<%=P_CON_KOTUHIFUTAN %></label>
								<input type="radio" <%If CLng(apOuenDataTbl(5,xIdx)) = 0 Then%>checked<%End If%> disabled/>応援元
								<input type="radio" <%If CLng(apOuenDataTbl(5,xIdx)) = 1 Then%>checked<%End If%> disabled/>応援先
							<%End If%>
						</td>
					<!-- クリア -->
					    <td width="60px" class="cell_field cell_center" nowrap>
							<%If apControl = "0" Then%>
							<div style="cursor: pointer;">
								<img src="<%=G_CON_IMG_BTN_CLEAR_SHORT%>" alt="クリア" class="img_button imgClear" onclick="asClear(<%=xIdx%>);"/>
							</div>
							<%End If%>
						</td>
					</tr>
				<%Next%>
            <input type="hidden" id="hidOuenDataCnt" name="hidOuenDataCnt" value="<%=apOuenDataCnt%>" />
		<%Else%>
            <input type="hidden" id="hidOuenDataCnt" name="hidOuenDataCnt" value="0" />
		<%End If%>

		<%If apRowIndexOuen > 0 Then%>
                <%Dim xStartIdx%>
                <%If apOuenDataCnt > 0 Then
                    xStartIdx = apOuenDataCnt
                Else
                    xStartIdx = 0 
                End If%>
				<%For xIdx = xStartIdx To apRowIndexOuen - 1%>
                <%
	            '部署ﾏｽﾀの取得
	            If Not(afGetTenpoBusyoData(apSelTenpoOuenData(0,xIdx), xRowOuenBusyoDataTbl)) Then
                    Exit Sub
	            End If
                %>
				<tr>
				<!-- 応援先店舗 -->
					<td class="cell_field" width="120px">
						<select id="selTenpo_<%=xIdx%>" name="selTenpo_<%=xIdx%>" style="width:100%" onchange="asOnChangeOuenTenpo();">
							<%For xTenpoIdx = 0 To Ubound(apTenpoDataTbl,2)%>
								<option value="<%=apTenpoDataTbl(0,xTenpoIdx)%>" <%If CLng(apTenpoDataTbl(0,xTenpoIdx))=CLng(apSelTenpoOuenData(0,xIdx)) Then Response.Write("selected") End If%>><%=apTenpoDataTbl(1,xTenpoIdx)%></option>
							<%Next%>
						</select>
                        <input type="hidden" id="hidTenpoCdBefore_<%=xIdx%>" name="hidTenpoCdBefore_<%=xIdx%>" value="<%=apSelTenpoOuenData(0,xIdx)%>" />
					</td>
				<!-- 応援先部署 -->
                    <%
                    xCompBushoCd = "0"
                    If CLng(apSelTenpoOuenData(0,xIdx)) <> 0 Then
                        xCompBushoCd = apSelTenpoOuenData(7,xIdx)
                    End If
                    %>
					<td class="cell_field" width="120px">
						<select id="selBusho_<%=xIdx%>" name="selBusho_<%=xIdx%>" style="width:100%">
							<%For xBusyoIdx = 0 To Ubound(xRowOuenBusyoDataTbl,2)%>
								<option value="<%=xRowOuenBusyoDataTbl(0,xBusyoIdx)%>" <%If Cstr(xRowOuenBusyoDataTbl(0,xBusyoIdx))=Cstr(xCompBushoCd) Then Response.Write("selected") End If%>><%=xRowOuenBusyoDataTbl(1,xBusyoIdx)%></option>
							<%Next%>
						</select>
					</td>
				<!-- 開始時間 -->
					<td class="cell_field cell_center" width="60px">
						<input type="text" id="txtStart_<%=xIdx%>" name="txtStart_<%=xIdx%>" class="txtNum5 txt_left txtStart" maxlength="5" 
						       onblur="cfValidateIsTime2(this,<%=apRndSyukkin%>,<%=KIRIAGE%>)" value="<%=apSelTenpoOuenData(3, xIdx)%>">
					</td>
				<!-- 終了時間 -->
					<td class="cell_field cell_center" width="60px">
						<input type="text" id="txtEnd_<%=xIdx%>" name="txtEnd_<%=xIdx%>" class="txtNum5 txt_left txtEnd" maxlength="5" 
						       onblur="cfValidateIsTime2(this,<%=apRndTaikin%>,<%=KIRISUTE%>)" value="<%=apSelTenpoOuenData(4, xIdx)%>">
					</td>
				<!-- 交通費 -->
					<td class="cell_field cell_center" nowrap>
					    <input type="text" id="txtMoney_<%=xIdx%>" name="txtMoney_<%=xIdx%>" class="txtNum10 txtMoney" maxlength="5" 
					           onchange="asOnblurTravelCost(<%=xIdx%>)" 
					           value="<%=cfFormatCommaNumber(apSelTenpoOuenData(1,xIdx), 0)%>">
                        <label><%=P_CON_YEN %>　<%=P_CON_KOTUHIFUTAN %></label>
						<input type="radio" value="0" id="rdoShiharai0_<%=xIdx%>" name="rdoShiharai_<%=xIdx%>" onclick="hidrdoShiharai_<%=xIdx%>.value=this.value;" <%If CLng(apKotuhiSiharaimoto(0, xIdx)) = 0 Then%>checked<%End If%>><label for="rdoShiharai0_<%=xIdx%>">応援元</label>
						<input type="radio" value="1" id="rdoShiharai1_<%=xIdx%>" name="rdoShiharai_<%=xIdx%>" onclick="hidrdoShiharai_<%=xIdx%>.value=this.value;" <%If CLng(apKotuhiSiharaimoto(0, xIdx)) = 1 Then%>checked<%End If%> ><label for="rdoShiharai1_<%=xIdx%>">応援先</label>
						<input type="hidden" id="hidrdoShiharai_<%=xIdx%>" class="hidrdoShiharai_<%=xIdx%>" name="hidrdoShiharai_<%=xIdx%>" value="<%=apKotuhiSiharaimoto(0, xIdx)%>" />					
						<input type="hidden" id="hidMoneyBefore_<%=xIdx%>" class="hidMoneyBefore_<%=xIdx%>" name="hidMoneyBefore_<%=xIdx%>" value="<%=apSelTenpoOuenData(1,xIdx)%>" />					
					</td>
				<!-- クリア -->
				    <td class="cell_field cell_center" nowrap width="60px">
						<div id="btnOuen" style="cursor: pointer;">
							<img src="<%=G_CON_IMG_BTN_CLEAR_SHORT%>" alt="クリア" class="img_button imgClear" onclick="asClear(<%=xIdx%>);"/>
						</div>
					</td>
				</tr>
				<%Next%>
		</tbody>
		</table>

        <%
	    '部署ﾏｽﾀの取得
	    If Not(afGetTenpoBusyoData(0, xRowOuenBusyoDataTbl)) Then
            Exit Sub
	    End If
        %>
		<table width="780px" class="tbl_radius tbl_shadow tbl_border" style="margin-left:12px; margin-right: 20px; display: none;">
		<tbody id="tbodyNew">
				<tr>
				<!-- 応援先店舗 -->
					<td class="cell_field" width="120px">
						<select id="selTenpo_dummyNo" name="selTenpo_dummyNo" style="width:100%" onchange="asOnChangeOuenTenpo();">
							<%For xTenpoIdx = 0 To Ubound(apTenpoDataTbl,2)%>
								<option value="<%=apTenpoDataTbl(0,xTenpoIdx)%>" <%If Cstr(apTenpoDataTbl(0,xTenpoIdx))=0 Then Response.Write("selected") End If%>><%=apTenpoDataTbl(1,xTenpoIdx)%></option>
							<%Next%>
						</select>
                        <input type="hidden" id="hidTenpoCdBefore_<%=xIdx%>" name="hidTenpoCdBefore_<%=xIdx%>" value="0" />
					</td>
				<!-- 応援先部署 -->
					<td class="cell_field" width="120px">
						<select id="selBusho_dummyNo" name="selBusho_dummyNo" style="width:100%">
							<%For xBusyoIdx = 0 To Ubound(xRowOuenBusyoDataTbl,2)%>
								<option value="<%=xRowOuenBusyoDataTbl(0,xBusyoIdx)%>" <%If Cstr(xRowOuenBusyoDataTbl(0,xBusyoIdx))=0 Then Response.Write("selected") End If%>><%=xRowOuenBusyoDataTbl(1,xBusyoIdx)%></option>
							<%Next%>
						</select>
					</td>
				<!-- 開始時間 -->
					<td class="cell_field cell_center" width="60px">
						<input type="text" id="txtStart_dummyNo" name="txtStart_<%=xIdx%>" class="txtNum5 txt_left txtStart" maxlength="5" 
						       onblur="cfValidateIsTime2(this,<%=apRndSyukkin%>,<%=KIRIAGE%>)" value="">
					</td>
				<!-- 終了時間 -->
					<td class="cell_field cell_center" width="60px">
						<input type="text" id="txtEnd_dummyNo" name="txtEnd_<%=xIdx%>" class="txtNum5 txt_left txtEnd" maxlength="5" 
						       onblur="cfValidateIsTime2(this,<%=apRndTaikin%>,<%=KIRISUTE%>)" value="">
					</td>
				<!-- 交通費 -->
					<td class="cell_field cell_center" nowrap>
					    <input type="text" id="txtMoney_dummyNo" name="txtMoney" class="txtNum10 txtMoney" maxlength="5" 
					           onchange="asOnblurTravelCost(dummyNo)" 
					           value="0">
                        <label><%=P_CON_YEN %>　<%=P_CON_KOTUHIFUTAN %></label>
						<input type="radio" value="0" id="rdoShiharai0_dummyNo" name="rdoShiharai_dummyNo" onclick="hidrdoShiharai_dummyNo.value=this.value;" checked><label for="rdoShiharai0_dummyNo">応援元</label>
						<input type="radio" value="1" id="rdoShiharai1_dummyNo" name="rdoShiharai_dummyNo" onclick="hidrdoShiharai_dummyNo.value=this.value;" ><label for="rdoShiharai1_dummyNo">応援先</label>
						<input type="hidden" id="hidrdoShiharai_dummyNo" class="hidrdoShiharai_dummyNo" name="hidrdoShiharai_dummyNo" value="0">					
						<input type="hidden" id="hidMoneyBefore_dummyNo" class="hidMoneyBefore_dummyNo" name="hidMoneyBefore_dummyNo" value="0">					
					</td>
				<!-- クリア -->
				    <td class="cell_field cell_center" nowrap width="60px">
						<div id="btnOuen" style="cursor: pointer;">
							<img src="<%=G_CON_IMG_BTN_CLEAR_SHORT%>" alt="クリア" class="img_button imgClear" onclick="asClear(dummyNo);"/>
						</div>
					</td>
				</tr>
		</tbody>
		</table>

		<%Else%>

		<table width="780px" class="tbl_radius tbl_shadow tbl_border" style="margin-left:12px; margin-right: 20px; display: none;">
		<tbody id="tbodyNew">
				<tr>
				<!-- 応援先店舗 -->
					<td class="cell_field" width="120px">
						<select id="selTenpo_dummyNo" name="selTenpo_dummyNo" style="width:100%" onchange="asOnChangeOuenTenpo();">
							<%For xTenpoIdx = 0 To Ubound(apTenpoDataTbl,2)%>
								<option value="<%=apTenpoDataTbl(0,xTenpoIdx)%>" <%If Cstr(apTenpoDataTbl(0,xTenpoIdx))=0 Then Response.Write("selected") End If%>><%=apTenpoDataTbl(1,xTenpoIdx)%></option>
							<%Next%>
						</select>
                        <input type="hidden" id="hidTenpoCdBefore_dummyNo" name="hidTenpoCdBefore_dummyNo" value="0" />
					</td>
				<!-- 応援先部署 -->
					<td class="cell_field" width="120px">
						<select id="selBusho_dummyNo" name="selBusho_dummyNo" style="width:100%">
							<%For xBusyoIdx = 0 To Ubound(apBusyoDataTbl,2)%>
								<option value="<%=apBusyoDataTbl(0,xBusyoIdx)%>" <%If Cstr(apBusyoDataTbl(0,xBusyoIdx))=0 Then Response.Write("selected") End If%>><%=apBusyoDataTbl(1,xBusyoIdx)%></option>
							<%Next%>
						</select>
					</td>
				<!-- 開始時間 -->
					<td class="cell_field cell_center" width="60px">
						<input type="text" id="txtStart_dummyNo" name="txtStart_<%=xIdx%>" class="txtNum5 txt_left txtStart" maxlength="5" 
						       onblur="cfValidateIsTime2(this,<%=apRndSyukkin%>,<%=KIRIAGE%>)" value="">
					</td>
				<!-- 終了時間 -->
					<td class="cell_field cell_center" width="60px">
						<input type="text" id="txtEnd_dummyNo" name="txtEnd_<%=xIdx%>" class="txtNum5 txt_left txtEnd" maxlength="5" 
						       onblur="cfValidateIsTime2(this,<%=apRndTaikin%>,<%=KIRISUTE%>)" value="">
					</td>
				<!-- 交通費 -->
					<td class="cell_field cell_center" nowrap>
					    <input type="text" id="txtMoney_dummyNo" name="txtMoney" class="txtNum10 txtMoney" maxlength="5" 
					           onchange="asOnblurTravelCost(dummyNo)" 
					           value="0">
                        <label><%=P_CON_YEN %>　<%=P_CON_KOTUHIFUTAN %></label>
						<input type="radio" value="0" id="rdoShiharai0_dummyNo" name="rdoShiharai_dummyNo" onclick="hidrdoShiharai_dummyNo.value=this.value;" <%If CLng(apKotuhiSiharaimoto(0, 0)) = 0 Then%>checked<%End If%>><label for="rdoShiharai0_dummyNo">応援元</label>
						<input type="radio" value="1" id="rdoShiharai1_dummyNo" name="rdoShiharai_dummyNo" onclick="hidrdoShiharai_dummyNo.value=this.value;" <%If CLng(apKotuhiSiharaimoto(0, 0)) = 1 Then%>checked<%End If%>><label for="rdoShiharai1_dummyNo">応援先</label>
						<input type="hidden" id="hidrdoShiharai_dummyNo" class="hidrdoShiharai_dummyNo" name="hidrdoShiharai_dummyNo" value="<%=apKotuhiSiharaimoto(0, 0)%>">					
						<input type="hidden" id="hidMoneyBefore_dummyNo" class="hidMoneyBefore_dummyNo" name="hidMoneyBefore_dummyNo" value="0">					
					</td>
				<!-- クリア -->
				    <td class="cell_field cell_center" nowrap width="60px">
						<div id="btnOuen" style="cursor: pointer;">
							<img src="<%=G_CON_IMG_BTN_CLEAR_SHORT%>" alt="クリア" class="img_button imgClear" onclick="asClear(dummyNo);"/>
						</div>
					</td>
				</tr>
		</tbody>
		</table>

		<%End If%>

        <% If apOuenDataCnt > 0 Then
                '応援ﾃﾞｰﾀがある場合、明細行数として取得
                If apRowIndexOuen = 0 Then
                    apRowIndexOuen = apOuenDataCnt
                End If
           End If
        %>

       <div style="width: 95%; margin-top:15px;margin-left:10px;">
		<% If CLng(apControl) = 0 Then%>
			<%'ﾎﾞﾀﾝ%>
			<img src="<% = G_CON_IMG_BTN_SUB_ADD_OUEN %>" id="imgAddRow" alt="応援先追加" class="img_button img_left" onclick="asAddRow();"/>
			<img src="<% = G_CON_IMG_BTN_SUB_TEMPSAVE %>" id="imgUpdate" alt="一時保存"   class="img_button img_right" onclick="asOuenUpdate();"/>
		<% End If%>
		</div>		
		<%'隠し項目%>
		<input type="hidden" id="OuenSessionId"       name="OuenSessionId"   value="<%=apSessionId%>"/>
		<input type="hidden" id="OuenCreateDate"      name="OuenCreateDate"  value="<%=apCreateDate%>"/>
		<input type="hidden" id="hidKigyoCd"          name="hidKigyoCd"      value="<%=apKigyoCd%>"/>
		<input type="hidden" id="hidOuenSyainCd"      name="hidOuenSyainCd"  value="<%=apsSyainCd%>"/>
		<input type="hidden" id="hidOuenShainTenpoCd" name="hidShainTenpoCd" value="<%=apShainTenpoCd%>"/>
		<input type="hidden" id="hidOuenShainBusyoCd" name="hidShainBusyoCd" value="<%=apShainBusyoCd%>"/>
		<input type="hidden" id="hidYMD"              name="hidYMD"          value="<%=apYMD%>"/>
        <input type="hidden" id="hidRowIndex"         name="hidRowIndex"     value="<%=xDataCnt%>" />
		<input type="hidden" id="hidMeisaiIndex"      name="hidMeisaiIndex"  value="<%=apMeisaiIndex%>" />
        <input type="hidden" id="hidRndSyukkin"       name="hidRndSyukkin"   value="<%=apRndSyukkin%>">
        <input type="hidden" id="hidRndTaikin"        name="hidRndTaikin"    value="<%=apRndTaikin%>">
        <input type="hidden" id="hidRowIndexOuen"     name="hidRowIndexOuen" value="<%=apRowIndexOuen%>" />
        <input type="hidden" id="hidKotuhiKasanKubun" name="hidKotuhiKasanKubun" value="<%=apJitenDataTbl(4, 0)%>" />
        <input type="hidden" id="hidClearOnOff"       name="hidClearOnOff"       value="<%=apClearOnOff%>" />
        <input type="hidden" id="hidJitenKotuhiMst"   name="hidJitenKotuhiMst"   value="0" />
        <input type="hidden" id="hidJitenKotuhiClr"   name="hidJitenKotuhiClr"   value="0" />
		<input type="hidden" id="hidProcID"           name="hidProcID"           value="<%=apstrID%>"/>


</form>

<%

	Call asOuenJavaScript
	
End Sub
%>
