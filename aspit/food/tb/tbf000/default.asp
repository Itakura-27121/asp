<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 24.6.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../sys_portal/default.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 勤怠ポータル
'*  備考        : 
'*  更新履歴    : 2011/05/06 Ver 001 版数を001とする  by 鈴木
'*              : Rev 12.9.4   新勤怠管理対応4次　by 高木
'*              : Rev 14.10.14 includeの見直し　by 江崎
'*              : Rev 14.10.27 勤怠シフト４次対応　by 藤本、安田
'*              : Rev 14.12.15 人件費警告金額設定の警告に項目追加　by 内田
'*              : Rev 14.12.18 ﾊﾟﾀｰﾝ未選択での更新時バグ対応・検索と入力リセットのボタン位置入替 by 内田
'*              : Rev 15.8.10  No15-035 店舗ごとに部署作成・時間表記対応 by 藤本
'*              : Rev 15.8.28 コメント入力改修 by 末永
'*              : Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'*              : Rev 16.12.13 No.16_064 特定企業における勤怠レスポンス低下の原因究明(s-270) by 土井
'*              : Rev 18.02.05 No.17_087 警告設定の労働時間チェックの対象 by 藤本
'*              : Rev 18.07.05 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 18.7.20  No.18_014 ポータル機能強化 by 松尾み、鈴木
'*              : Rev 19.5.30  No.17_089 勤怠大改修PJ_3次（s-682）[表示用社員CD]表示対応  by 力久
'*              : Rev 20.2.21 No.19_017  警告機能追加(s-939、s-1006) by 田中(瑞)
'*              : Rev 20.5.28  No.112  テストデータ作成自動化 by 力久
'*              : Rev 20.7.8   No.171  労働時間警告使用フラグ新勤怠2018時正常化対応 (help-5756) by tamura
'*              : Rev 21.7.30 【保守対応】 No.239 食材マスタで更新エラーとなる不具合(help-6614) by 松尾
'*              : Rev 21.8.13  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No8 by 吉村
'*              : Rev 22.1.31  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 22.2.2  【保守対応】 No.327 新勤怠2018利用で勤怠ポータルから旧勤怠の勤怠入力に遷移制御追加(help-7454) by tamura
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 22.11.19  V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'*              : Rev 24.6.17   V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
%>
<%

	SESSION("PROCID") = "TBF000"
	
	'共通変数に値をセット
	agstrDefault_HeaderTitle     = "勤怠管理システム"
	agintDefault_SystemId        = SYS_PORTAL_ID_KINTAI
	agintDefault_SystemLoginKbn  = SYS_PORTAL_ID_LOGIN_KBN_NORMAL
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		agstrDefault_CssFilePass     = "../tb/tbf000/ss_noframe.css"
		agstrDefault_PortalPagePass  = "../tb/tbf000/portal.asp"
	Else
		agstrDefault_CssFilePass     = "../tb/tbf000/ss_frame.css?20220131a"
        agstrDefault_PortalPagePass  = "../../tb/tbf000/portal.asp"
        
        '初期表示画面判定
        If Trim(CStr(Request("hidTopPortal"))) <> "" Then
            agstrDefault_PortalPagePass  = "../../" & Trim(CStr(Request("hidTopPortal"))) & "/default.asp"
        End If
        
        '↓旧ポータル互換用コード（不要になった時点で除去）
        If Trim(CStr(Request("hidTopPortal"))) = "1" Then
            agstrDefault_PortalPagePass  = "../../tb/tbf050/default.asp"
        End If

	End If
	agstrDefault_BackImageHeader = "sm_tb.gif"
	agstrDefault_BackImageCategory = "ssm_tb.gif"
	agstrDefault_MenuTitleImage = "title_sm_tb.gif"
	
	'メイン処理呼出
	Call asMain
%>

