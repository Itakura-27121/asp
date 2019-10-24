<%
'************************************************************************
'*	ファイル名		: include_ForOld.asp
'*	モジュール名	: INCLUDE一括呼び出しファイル(旧系向け)
'*	機能概要		: 新系ポータルで旧系画面を使うためのinclude呼び出し
'*	備考			:
'*  更新履歴		: Rev 12.3.27 新規作成 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="vbs_vbscript.asp"-->	<% 'vbScript標準関数ファイル %>
<!--#INCLUDE FILE="vbs_html.asp"-->		<% '共通HTML定義ファイル %>
<%
	'vbs_const.aspからの互換用抜粋
'デバイス種別（形状・OS）
	Const G_CON_DEVICE_PC				=   1	'PC
	Const G_CON_DEVICE_FEATURE_PHONE	=   2	'フィーチャー・フォン（一般携帯・ガラケー：判定未対応）
	Const G_CON_DEVICE_SMARTPHONE		=   4	'スマートフォン
	Const G_CON_DEVICE_TABLET			=   8	'タブレット
	Const G_CON_DEVICE_IOS				=  16	'iOS
	Const G_CON_DEVICE_ANDROID			=  32	'Android
	Const G_CON_DEVICE_WINMOBILE		=  64	'Windowsモバイル（判定未対応）
'デバイス定数
	Const G_CON_DEVICE_IPHONE			=  20	'iPhone
	Const G_CON_DEVICE_IPAD				=  24	'iPad
	Const G_CON_DEVICE_ANDROID_PHONE	=  36	'Android携帯
	Const G_CON_DEVICE_ANDROID_TABLET	=  40	'Androidタブレット
%>