#!/usr/bin/env python3
"""
地域まちづくり会社による商店街活性化事例の類型化Excelファイル生成スクリプト
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference, PieChart


# ─────────────────────────────────────────────────────────────────────────────
# データ定義
# ─────────────────────────────────────────────────────────────────────────────

CASES = [
    {
        "no": 1,
        "会社名": "黒壁株式会社",
        "都道府県": "滋賀県",
        "市区町村": "長浜市",
        "設立年": 1988,
        "対象エリア": "長浜市中心市街地（黒壁スクエア）",
        "事業類型1": "観光・文化施設整備",
        "事業類型2": "空き店舗活用",
        "主な取り組み": "江戸時代の商家「黒壁銀行」を核に、古い蔵・町家をガラス工芸店・美術館・カフェに転換。黒壁スクエアとして整備し、ガラスアート体験も提供。",
        "成果・効果": "年間200万人超の観光客を集客。開業後5年で周辺店舗数が3倍以上に増加。全国の第三セクターまちづくりのモデルケースに。",
        "資本形態": "第三セクター（官民共同）",
        "特記事項": "全国初の「まちづくり第三セクター成功事例」として国内外で評価。民間主導の経営スタイルを徹底。",
    },
    {
        "no": 2,
        "会社名": "丸亀町まちづくり株式会社",
        "都道府県": "香川県",
        "市区町村": "高松市",
        "設立年": 2006,
        "対象エリア": "高松丸亀町商店街",
        "事業類型1": "不動産活用・再開発",
        "事業類型2": "エリアマネジメント",
        "主な取り組み": "土地所有者から土地を定期借地権で一括集約し、商業・住宅・医療が複合したA街区を再開発。区分所有解消モデルを構築。",
        "成果・効果": "再開発後に歩行者通行量が約2倍に増加。空き店舗率が大幅改善。全国最長級商店街の再生モデルとして注目。",
        "資本形態": "民間主体（商店街振興組合出資）",
        "特記事項": "定期借地権を活用した区分所有解消は全国初。TMO（タウンマネジメント機関）の先進事例。",
    },
    {
        "no": 3,
        "会社名": "飯田まちづくりカンパニー株式会社",
        "都道府県": "長野県",
        "市区町村": "飯田市",
        "設立年": 2003,
        "対象エリア": "飯田市中心市街地（りんご並木周辺）",
        "事業類型1": "空き店舗活用・テナントマッチング",
        "事業類型2": "創業支援・インキュベーション",
        "主な取り組み": "中心市街地の空き店舗をリノベーションし、チャレンジショップとして若手起業家に貸し出し。商業施設「ZACC」の運営。",
        "成果・効果": "チャレンジショップからの独立開業率が高く、中心部への新規出店を促進。空き店舗率の改善に貢献。",
        "資本形態": "第三セクター（市・商工会議所・民間）",
        "特記事項": "中心市街地活性化基本計画の中核的担い手として機能。TMO認定機関。",
    },
    {
        "no": 4,
        "会社名": "NPO法人尾道空き家再生プロジェクト",
        "都道府県": "広島県",
        "市区町村": "尾道市",
        "設立年": 2007,
        "対象エリア": "尾道市斜面市街地（山手地区）",
        "事業類型1": "空き店舗活用・テナントマッチング",
        "事業類型2": "不動産活用・リノベーション",
        "主な取り組み": "斜面地の空き家をDIYリノベーションし、ゲストハウス・カフェ・アトリエとして再生。空き家バンクと移住者マッチングを実施。",
        "成果・効果": "活動開始から100棟超の空き家を再生。移住者数の増加、観光客の増加（年間60万人超）。「尾道モデル」として全国に波及。",
        "資本形態": "NPO法人（民間主体）",
        "特記事項": "低コストDIYリノベーションと移住促進の組み合わせが先駆的。ゲストハウス「あなごのねどこ」は全国的知名度。",
    },
    {
        "no": 5,
        "会社名": "株式会社グリーンバレー",
        "都道府県": "徳島県",
        "市区町村": "名西郡神山町",
        "設立年": 1999,
        "対象エリア": "神山町中心部",
        "事業類型1": "創業支援・インキュベーション",
        "事業類型2": "空き店舗活用・テナントマッチング",
        "主な取り組み": "IT企業のサテライトオフィス誘致を核に、空き家・空き店舗の改修・マッチング。「神山バレー」ブランドで移住促進。",
        "成果・効果": "20社超のIT企業サテライトオフィス誘致。社会減から社会増への転換（2011年）。「神山モデル」は地方創生の先進事例として国内外で評価。",
        "資本形態": "民間NPO→株式会社",
        "特記事項": "アーティスト・イン・レジデンスから出発し、IT企業誘致に発展。国交省・総務省の先進事例に選定。",
    },
    {
        "no": 6,
        "会社名": "北九州家守舎株式会社",
        "都道府県": "福岡県",
        "市区町村": "北九州市",
        "設立年": 2013,
        "対象エリア": "小倉魚町・旦過市場周辺",
        "事業類型1": "不動産活用・リノベーション",
        "事業類型2": "エリアマネジメント",
        "主な取り組み": "旧市街地の古い建物をリノベーションし、飲食・クリエイター向け小規模オフィスとして再生。「リノベーションまちづくり」手法を採用。",
        "成果・効果": "数十件のリノベーション物件による新規出店支援。エリア価値の向上と若年層の来街増加。",
        "資本形態": "民間（リノベーション専門会社）",
        "特記事項": "嶋田洋平氏が主導する「リノベーションまちづくり」の実践拠点。行政との協働でエリアリノベーション事業を展開。",
    },
    {
        "no": 7,
        "会社名": "株式会社まちづくり三鷹",
        "都道府県": "東京都",
        "市区町村": "三鷹市",
        "設立年": 2000,
        "対象エリア": "三鷹市中心市街地",
        "事業類型1": "エリアマネジメント",
        "事業類型2": "創業支援・インキュベーション",
        "主な取り組み": "ICT活用によるまちづくり支援、産業インキュベーション施設の運営、電子商取引支援。市との協働でデジタル行政サービスも提供。",
        "成果・効果": "インキュベーション施設から多数の企業が独立。ICTまちづくりの先進モデルとして総務省から評価。",
        "資本形態": "第三セクター（市・民間共同）",
        "特記事項": "自治体との協働型第三セクターの成功例。行政DXとまちづくりを一体的に推進。",
    },
    {
        "no": 8,
        "会社名": "会津まちづくり株式会社",
        "都道府県": "福島県",
        "市区町村": "会津若松市",
        "設立年": 2002,
        "対象エリア": "会津若松市中心市街地（七日町通り等）",
        "事業類型1": "空き店舗活用・テナントマッチング",
        "事業類型2": "観光・文化施設整備",
        "主な取り組み": "歴史的建物・蔵の改修によるショップ・ギャラリー整備。七日町通りの景観整備と情報発信。空き店舗への出店支援。",
        "成果・効果": "七日町通りの来訪者増加。蔵を活用した個性的店舗の出店。会津の歴史・文化を活かした観光まちづくりの推進。",
        "資本形態": "第三セクター",
        "特記事項": "蔵の町並み保全と商業活性化を両立。中心市街地活性化基本計画に基づくTMO機能を担う。",
    },
    {
        "no": 9,
        "会社名": "門前まち工房（有限会社トラストネットワーク）",
        "都道府県": "長野県",
        "市区町村": "長野市",
        "設立年": 2008,
        "対象エリア": "善光寺門前町（東町・西町・権堂周辺）",
        "事業類型1": "不動産活用・リノベーション",
        "事業類型2": "コミュニティスペース運営",
        "主な取り組み": "古い蔵・町家を活用したカフェ・ギャラリー・シェアオフィスに再生。「門前暮らし」を提案し、若者の定住・創業を促進。",
        "成果・効果": "空き家・空き店舗の活用件数増加。門前エリアへの若い移住者・創業者が増加。全国のリノベーションまちづくりの先進事例に。",
        "資本形態": "民間（コミュニティビジネス）",
        "特記事項": "「ナカマチ商店街」の再生をリード。善光寺参道沿いの歴史的街並みを活かしたリノベーションが評価。",
    },
    {
        "no": 10,
        "会社名": "株式会社まちづくりとやま",
        "都道府県": "富山県",
        "市区町村": "富山市",
        "設立年": 2002,
        "対象エリア": "富山市中心市街地（総曲輪・西町地区）",
        "事業類型1": "エリアマネジメント",
        "事業類型2": "空き店舗活用・テナントマッチング",
        "主な取り組み": "コンパクトシティ政策と連携した中心市街地の商業・居住機能強化。空き店舗情報の一元管理とテナントマッチング。",
        "成果・効果": "LRT整備と連動した中心部居住人口の増加。空き店舗率の改善。富山市のコンパクトシティ政策を民間側から支える。",
        "資本形態": "第三セクター（市・民間出資）",
        "特記事項": "富山市のコンパクトシティ政策（公共交通沿線居住）の民間実施機関として機能。",
    },
    {
        "no": 11,
        "会社名": "高松丸亀町壱番街株式会社（参考：TMO連携）",
        "都道府県": "香川県",
        "市区町村": "高松市",
        "設立年": 1997,
        "対象エリア": "高松丸亀町商店街1番街",
        "事業類型1": "市場・マルシェ運営",
        "事業類型2": "エリアマネジメント",
        "主な取り組み": "商店街の自主管理・運営、イベント企画、商店街全体のブランディング。",
        "成果・効果": "高松丸亀町商店街の歩行者通行量維持・増加。地方商店街の自主管理モデルとして評価。",
        "資本形態": "商店街振興組合系",
        "特記事項": "丸亀町まちづくり㈱と連携し、商店街運営の両輪を担う。",
    },
    {
        "no": 12,
        "会社名": "株式会社長崎さるく社",
        "都道府県": "長崎県",
        "市区町村": "長崎市",
        "設立年": 2006,
        "対象エリア": "長崎市中心市街地・観光エリア全域",
        "事業類型1": "観光・文化施設整備",
        "事業類型2": "イベント・集客企画",
        "主な取り組み": "「長崎さるく博」から発展した着地型観光事業。ガイドツアー「さるく」の商品化・運営。地域の人・文化・歴史を活かした体験プログラム。",
        "成果・効果": "2006年博覧会で330万人来場。さるくツアーは年間数万人が参加。着地型観光の先進モデルとして全国に普及。",
        "資本形態": "第三セクター",
        "特記事項": "「さるく」は長崎弁で「ぶらぶら歩く」の意。まち歩き観光の全国的先駆け。",
    },
    {
        "no": 13,
        "会社名": "株式会社大丸有まちづくり協議会（大手町・丸の内・有楽町エリマネ）",
        "都道府県": "東京都",
        "市区町村": "千代田区",
        "設立年": 1996,
        "対象エリア": "大手町・丸の内・有楽町地区",
        "事業類型1": "エリアマネジメント",
        "事業類型2": "イベント・集客企画",
        "主な取り組み": "大丸有エリアのエリアマネジメント推進。公開空地のオープン化、丸の内仲通りのオープンカフェ、「丸の内朝大学」等のソフト事業。",
        "成果・効果": "仲通りの歩行者数増加。オフィス集積を活かしたランチ・週末集客向上。日本の大都市エリアマネジメントの模範事例。",
        "資本形態": "民間（大企業コンソーシアム）",
        "特記事項": "三菱地所が主導。大都市型エリアマネジメントの先進事例として国内外で評価。",
    },
    {
        "no": 14,
        "会社名": "株式会社えちてつ旅行",
        "都道府県": "福井県",
        "市区町村": "福井市",
        "設立年": 2011,
        "対象エリア": "福井市・えちぜん鉄道沿線",
        "事業類型1": "観光・文化施設整備",
        "事業類型2": "イベント・集客企画",
        "主な取り組み": "えちぜん鉄道沿線の観光プロモーション、着地型旅行商品開発、沿線商店街と連携したスタンプラリー等の企画。",
        "成果・効果": "沿線利用者の増加。沿線商店街への誘客効果。鉄道と商店街の連携モデルとして注目。",
        "資本形態": "鉄道事業者系列",
        "特記事項": "地方鉄道の沿線活性化と商店街振興を一体的に推進するユニークなモデル。",
    },
    {
        "no": 15,
        "会社名": "株式会社飛騨の里文化財研究所（飛騨古川まちづくり）",
        "都道府県": "岐阜県",
        "市区町村": "飛騨市",
        "設立年": 2005,
        "対象エリア": "飛騨古川町中心市街地",
        "事業類型1": "観光・文化施設整備",
        "事業類型2": "不動産活用・リノベーション",
        "主な取り組み": "伝統的建造物の保全・活用、酒蔵・古民家を活かした観光拠点整備。古川祭との連携によるまち全体の観光化。",
        "成果・効果": "映画「君の名は。」聖地として訪問客急増（年間100万人超）。古い街並み保全と観光振興の両立。",
        "資本形態": "民間・NPO連携",
        "特記事項": "国の重要伝統的建造物群保存地区の活用モデル。映画・アニメとの連携による観光振興。",
    },
    {
        "no": 16,
        "会社名": "株式会社ジェイ・スピリット（高知・ひろめ市場）",
        "都道府県": "高知県",
        "市区町村": "高知市",
        "設立年": 1997,
        "対象エリア": "高知市追手筋・ひろめ市場",
        "事業類型1": "市場・マルシェ運営",
        "事業類型2": "イベント・集客企画",
        "主な取り組み": "旧百貨店跡地を改修した屋内型市場「ひろめ市場」の運営。地元の食・文化を集約した観光集客施設として整備。",
        "成果・効果": "年間200万人超の来場者。高知の観光名所として定着。周辺商店街への波及効果。飲食テナント60店以上が出店。",
        "資本形態": "民間",
        "特記事項": "地方都市における屋内型パブリックマーケットの成功事例。「土佐の食」を核にした集客モデル。",
    },
    {
        "no": 17,
        "会社名": "株式会社水戸まちづくり",
        "都道府県": "茨城県",
        "市区町村": "水戸市",
        "設立年": 2003,
        "対象エリア": "水戸市中心市街地（大工町・泉町地区）",
        "事業類型1": "空き店舗活用・テナントマッチング",
        "事業類型2": "エリアマネジメント",
        "主な取り組み": "中心市街地の空き店舗データベース整備とテナントマッチング。チャレンジショップ運営。駐車場整備・管理。",
        "成果・効果": "空き店舗への出店支援実績多数。中心市街地の商業機能維持に貢献。",
        "資本形態": "第三セクター",
        "特記事項": "TMO（中心市街地活性化機関）として認定。駐車場事業による収益で他事業を支援するモデル。",
    },
    {
        "no": 18,
        "会社名": "株式会社仙台まちづくりセンター",
        "都道府県": "宮城県",
        "市区町村": "仙台市",
        "設立年": 1998,
        "対象エリア": "仙台市中心部（一番町・クリスロード商店街周辺）",
        "事業類型1": "エリアマネジメント",
        "事業類型2": "イベント・集客企画",
        "主な取り組み": "中心市街地の総合的なマネジメント。「仙台七夕まつり」等大型イベントの支援・企画調整。商業統計調査・情報提供。",
        "成果・効果": "仙台七夕まつりへの年間200万人超の集客維持。商店街振興組合との連携強化。",
        "資本形態": "第三セクター",
        "特記事項": "東北最大の商業集積を支えるエリアマネジメント機関。震災復興においても中心的役割を担う。",
    },
    {
        "no": 19,
        "会社名": "株式会社佐賀・宿場の会（伊万里まちづくり）",
        "都道府県": "佐賀県",
        "市区町村": "伊万里市",
        "設立年": 2004,
        "対象エリア": "伊万里市中心市街地",
        "事業類型1": "観光・文化施設整備",
        "事業類型2": "空き店舗活用・テナントマッチング",
        "主な取り組み": "伊万里焼の産地として古い蔵・店舗を改修し、工芸品ショップ・体験施設を整備。伊万里焼まつりとの連携。",
        "成果・効果": "伊万里焼を目的とした来訪者の増加。空き店舗の工芸品関連店舗への転換。",
        "資本形態": "第三セクター・NPO連携",
        "特記事項": "産地の伝統産業（伊万里焼）を核にした商店街活性化モデル。",
    },
    {
        "no": 20,
        "会社名": "株式会社天文館まちづくり",
        "都道府県": "鹿児島県",
        "市区町村": "鹿児島市",
        "設立年": 2007,
        "対象エリア": "天文館地区（南九州最大の商業集積）",
        "事業類型1": "エリアマネジメント",
        "事業類型2": "イベント・集客企画",
        "主な取り組み": "天文館エリアの総合的なプロモーション。週末・夜間の集客イベント企画。デジタルサイネージ・Wi-Fi環境整備による回遊性向上。",
        "成果・効果": "天文館エリアへの集客維持。夜間経済の活性化。鹿児島市中心部の競争力維持に貢献。",
        "資本形態": "第三セクター（商店街・市共同）",
        "特記事項": "九州・南西諸島の中枢商業地を支えるエリアマネジメント機関。",
    },
    {
        "no": 21,
        "会社名": "株式会社まちづくり松山",
        "都道府県": "愛媛県",
        "市区町村": "松山市",
        "設立年": 2001,
        "対象エリア": "松山市中心市街地（大街道・銀天街商店街）",
        "事業類型1": "エリアマネジメント",
        "事業類型2": "空き店舗活用・テナントマッチング",
        "主な取り組み": "中心市街地の空き店舗活用支援、テナントリーシング、商業機能強化。坊っちゃん列車・道後温泉との観光連携企画。",
        "成果・効果": "空き店舗率の一定改善。商業機能の維持・強化。道後温泉との連携による観光誘客効果。",
        "資本形態": "第三セクター",
        "特記事項": "TMO機能を担いながら、観光資源（道後温泉・坊っちゃん列車）との連携を重視。",
    },
    {
        "no": 22,
        "会社名": "株式会社まちづくり西尾",
        "都道府県": "愛知県",
        "市区町村": "西尾市",
        "設立年": 2009,
        "対象エリア": "西尾市中心市街地",
        "事業類型1": "観光・文化施設整備",
        "事業類型2": "市場・マルシェ運営",
        "主な取り組み": "抹茶の産地・西尾を活かした抹茶テーマの商業施設「西尾の抹茶」整備。農産物直売市場との連携。抹茶体験プログラムの開発。",
        "成果・効果": "抹茶ブームを背景に観光客増加。抹茶関連商品の販売額増加。地域ブランド「西尾抹茶」の確立。",
        "資本形態": "第三セクター（市・商工会議所・民間）",
        "特記事項": "地域特産品（抹茶）を核にした産業観光まちづくりの好事例。",
    },
    {
        "no": 23,
        "会社名": "株式会社城下町長府まちづくり",
        "都道府県": "山口県",
        "市区町村": "下関市",
        "設立年": 2004,
        "対象エリア": "長府城下町地区",
        "事業類型1": "観光・文化施設整備",
        "事業類型2": "不動産活用・リノベーション",
        "主な取り組み": "城下町の歴史的建物（武家屋敷・寺社など）を活用した観光拠点整備。まち歩きマップ作成・ガイドツアー運営。",
        "成果・効果": "城下町エリアへの来訪者増加。歴史的建物の保全と観光活用の両立。",
        "資本形態": "第三セクター・NPO連携",
        "特記事項": "城下町の歴史資源を活かした観光まちづくりモデル。",
    },
    {
        "no": 24,
        "会社名": "株式会社泉佐野まちづくり",
        "都道府県": "大阪府",
        "市区町村": "泉佐野市",
        "設立年": 2000,
        "対象エリア": "泉佐野市中心商店街（日根野・中庄地区）",
        "事業類型1": "空き店舗活用・テナントマッチング",
        "事業類型2": "コミュニティスペース運営",
        "主な取り組み": "関西国際空港周辺の商店街活性化。空き店舗を活用したコミュニティカフェ・多世代交流スペースの運営。",
        "成果・効果": "空港アクセス需要を活かした来訪者の取り込み。地域住民の交流拠点としてのコミュニティスペース定着。",
        "資本形態": "第三セクター",
        "特記事項": "関西国際空港という大型集客施設を隣接しながら、地域商業の維持に取り組む。",
    },
    {
        "no": 25,
        "会社名": "株式会社鶴岡まちづくり",
        "都道府県": "山形県",
        "市区町村": "鶴岡市",
        "設立年": 2005,
        "対象エリア": "鶴岡市中心市街地（銀座商店街・文化通り）",
        "事業類型1": "空き店舗活用・テナントマッチング",
        "事業類型2": "観光・文化施設整備",
        "主な取り組み": "食文化（ユネスコ食文化創造都市）を核にしたまちづくり。空き店舗への食関連店舗誘致。食イベントの企画・運営。",
        "成果・効果": "「食の都 庄内」ブランドと連動した観光客増加。食関連の新規出店促進。",
        "資本形態": "第三セクター・民間連携",
        "特記事項": "ユネスコ食文化創造都市認定（2014年）と連動したまちづくりが特色。",
    },
]

# 類型の定義と説明
TYPE_DEFINITIONS = {
    "空き店舗活用・テナントマッチング": "空き店舗の情報収集・データベース化、出店希望者とのマッチング、チャレンジショップ運営など",
    "不動産活用・リノベーション": "古い建物・空き家のリノベーションによる新たな用途への転換・価値創出",
    "イベント・集客企画": "商店街・エリアへの集客を目的としたイベント・祭り・マルシェ等の企画・運営",
    "エリアマネジメント": "地区全体の環境整備・維持管理・情報発信・ブランディングの総合的マネジメント",
    "創業支援・インキュベーション": "新規創業者・若手事業者の育成・支援・インキュベーション施設運営",
    "観光・文化施設整備": "観光客の誘致を目的とした施設整備・着地型観光商品開発・観光案内",
    "市場・マルシェ運営": "屋内外の市場・マルシェ・直売所の整備・運営",
    "コミュニティスペース運営": "地域住民の交流・活動拠点となるコミュニティスペースの整備・運営",
}

# 資本形態の定義
CAPITAL_TYPES = {
    "第三セクター（官民共同）": "行政と民間が共同出資する第三セクター方式",
    "第三セクター": "行政と民間の共同出資（広義）",
    "民間主体（商店街振興組合出資）": "商店街振興組合等が主体となる民間主導型",
    "民間（リノベーション専門会社）": "民間企業が主体となるリノベーション特化型",
    "NPO法人（民間主体）": "NPO法人として設立された民間主体型",
    "民間NPO→株式会社": "NPOから株式会社に転換した発展型",
    "民間": "純粋な民間企業",
    "民間（大企業コンソーシアム）": "大企業複数が参加するコンソーシアム型",
    "鉄道事業者系列": "鉄道事業者が出資・設立した関連会社型",
    "民間・NPO連携": "民間企業とNPOが連携した混合型",
    "商店街振興組合系": "商店街振興組合が主体となる自治型",
    "第三セクター（市・民間出資）": "市と民間企業の共同出資",
    "第三セクター（市・商工会議所・民間）": "市・商工会議所・民間の三者共同出資",
    "第三セクター・NPO連携": "第三セクターとNPOの連携型",
    "第三セクター・民間連携": "第三セクターと民間の連携型",
    "第三セクター（商店街・市共同）": "商店街と市が共同出資する第三セクター",
}

# 地方区分
REGION_MAP = {
    "北海道": "北海道・東北",
    "青森県": "北海道・東北", "岩手県": "北海道・東北", "宮城県": "北海道・東北",
    "秋田県": "北海道・東北", "山形県": "北海道・東北", "福島県": "北海道・東北",
    "茨城県": "関東", "栃木県": "関東", "群馬県": "関東",
    "埼玉県": "関東", "千葉県": "関東", "東京都": "関東", "神奈川県": "関東",
    "新潟県": "中部", "富山県": "中部", "石川県": "中部", "福井県": "中部",
    "山梨県": "中部", "長野県": "中部", "岐阜県": "中部",
    "静岡県": "中部", "愛知県": "中部",
    "三重県": "近畿", "滋賀県": "近畿", "京都府": "近畿",
    "大阪府": "近畿", "兵庫県": "近畿", "奈良県": "近畿", "和歌山県": "近畿",
    "鳥取県": "中国・四国", "島根県": "中国・四国", "岡山県": "中国・四国",
    "広島県": "中国・四国", "山口県": "中国・四国",
    "徳島県": "中国・四国", "香川県": "中国・四国", "愛媛県": "中国・四国", "高知県": "中国・四国",
    "福岡県": "九州・沖縄", "佐賀県": "九州・沖縄", "長崎県": "九州・沖縄",
    "熊本県": "九州・沖縄", "大分県": "九州・沖縄", "宮崎県": "九州・沖縄",
    "鹿児島県": "九州・沖縄", "沖縄県": "九州・沖縄",
}


# ─────────────────────────────────────────────────────────────────────────────
# スタイル定義
# ─────────────────────────────────────────────────────────────────────────────

def header_fill(r, g, b):
    return PatternFill(start_color=f"{r:02X}{g:02X}{b:02X}",
                       end_color=f"{r:02X}{g:02X}{b:02X}", fill_type="solid")

def thin_border():
    s = Side(style="thin", color="BBBBBB")
    return Border(left=s, right=s, top=s, bottom=s)

def medium_border():
    s = Side(style="medium", color="888888")
    return Border(left=s, right=s, top=s, bottom=s)

HDR_FONT   = Font(name="游ゴシック", bold=True, size=10, color="FFFFFF")
BODY_FONT  = Font(name="游明朝",     bold=False, size=9)
TITLE_FONT = Font(name="游ゴシック", bold=True,  size=14, color="1F3864")
SUB_FONT   = Font(name="游ゴシック", bold=True,  size=10, color="1F3864")

FILL_NAVY   = header_fill(31, 56, 100)   # #1F3864
FILL_BLUE   = header_fill(68, 114, 196)  # #4472C4
FILL_TEAL   = header_fill(70, 130, 130)  # subheader teal
FILL_GREEN  = header_fill(84, 130, 53)   # #548235
FILL_ORANGE = header_fill(197, 90, 17)   # #C55A11
FILL_PURPLE = header_fill(112, 48, 160)  # #7030A0
FILL_GREY   = header_fill(242, 242, 242)
FILL_WHITE  = header_fill(255, 255, 255)

TYPE_COLORS = {
    "空き店舗活用・テナントマッチング": header_fill(255, 192, 0),    # amber
    "不動産活用・リノベーション":       header_fill(255, 102, 0),    # orange
    "イベント・集客企画":               header_fill(0, 176, 240),    # sky blue
    "エリアマネジメント":               header_fill(68, 114, 196),   # blue
    "創業支援・インキュベーション":     header_fill(112, 48, 160),   # purple
    "観光・文化施設整備":               header_fill(84, 130, 53),    # green
    "市場・マルシェ運営":               header_fill(197, 90, 17),    # dark orange
    "コミュニティスペース運営":         header_fill(31, 73, 125),    # dark navy
}

TYPE_FONTS = {k: Font(name="游ゴシック", bold=True, size=9, color="FFFFFF")
              for k in TYPE_COLORS}


def set_cell(ws, row, col, value, font=None, fill=None, align=None, border=None, num_fmt=None):
    cell = ws.cell(row=row, column=col, value=value)
    if font:   cell.font      = font
    if fill:   cell.fill      = fill
    if align:  cell.alignment = align
    if border: cell.border    = border
    if num_fmt: cell.number_format = num_fmt
    return cell


WRAP_CENTER = Alignment(wrap_text=True, vertical="center", horizontal="center")
WRAP_LEFT   = Alignment(wrap_text=True, vertical="center", horizontal="left")
CENTER      = Alignment(vertical="center", horizontal="center")
LEFT        = Alignment(vertical="center", horizontal="left")


# ─────────────────────────────────────────────────────────────────────────────
# Sheet 1: 事例一覧
# ─────────────────────────────────────────────────────────────────────────────

def build_sheet_cases(wb):
    ws = wb.create_sheet("事例一覧")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"

    # タイトル行
    ws.merge_cells("A1:N1")
    tc = ws["A1"]
    tc.value = "地域まちづくり会社による商店街・中心市街地活性化事例一覧"
    tc.font  = TITLE_FONT
    tc.alignment = CENTER
    tc.fill = header_fill(217, 226, 243)
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:N2")
    sc = ws["A2"]
    sc.value = "（調査基準日：2026年5月現在　全25事例）"
    sc.font  = Font(name="游ゴシック", size=9, color="666666")
    sc.alignment = CENTER
    ws.row_dimensions[2].height = 16

    # ヘッダー
    headers = [
        ("No",         4),
        ("会社名・組織名", 30),
        ("都道府県",    10),
        ("市区町村",    12),
        ("設立年",      8),
        ("対象エリア",  28),
        ("事業類型①",  20),
        ("事業類型②",  20),
        ("資本形態",    20),
        ("主な取り組み",    40),
        ("主な成果・効果",  35),
        ("特記事項",    35),
        ("地方区分",    12),
        ("設立年代",     8),
    ]

    col_widths = [h[1] for h in headers]
    for i, (w,) in enumerate([(c,) for c in col_widths], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.row_dimensions[3].height = 30
    for ci, (hname, _) in enumerate(headers, 1):
        set_cell(ws, 3, ci, hname,
                 font=HDR_FONT, fill=FILL_NAVY,
                 align=WRAP_CENTER, border=thin_border())

    # データ行
    for ri, c in enumerate(CASES, 1):
        row = ri + 3
        ws.row_dimensions[row].height = 72
        bg = FILL_GREY if ri % 2 == 0 else FILL_WHITE

        region = REGION_MAP.get(c["都道府県"], "不明")
        decade = f"{(c['設立年'] // 10) * 10}年代"

        row_data = [
            c["no"], c["会社名"], c["都道府県"], c["市区町村"],
            c["設立年"], c["対象エリア"],
            c["事業類型1"], c["事業類型2"],
            c["資本形態"], c["主な取り組み"],
            c["成果・効果"], c["特記事項"],
            region, decade,
        ]

        for ci, val in enumerate(row_data, 1):
            align = CENTER if ci in (1, 3, 4, 5, 13, 14) else WRAP_LEFT
            f = BODY_FONT
            fill = bg

            if ci == 1:
                f = Font(name="游ゴシック", bold=True, size=10, color="1F3864")
            elif ci == 7:  # 事業類型①
                t = str(val)
                fill = TYPE_COLORS.get(t, bg)
                f    = TYPE_FONTS.get(t, Font(name="游ゴシック", bold=True, size=9, color="000000"))
                align = WRAP_CENTER
            elif ci == 8:  # 事業類型②
                t = str(val)
                fill = TYPE_COLORS.get(t, bg)
                f    = TYPE_FONTS.get(t, Font(name="游ゴシック", bold=True, size=9, color="000000"))
                align = WRAP_CENTER
            elif ci == 5:  # 設立年
                f = Font(name="游ゴシック", size=9, color="444444")

            set_cell(ws, row, ci, val, font=f, fill=fill, align=align, border=thin_border())

    return ws


# ─────────────────────────────────────────────────────────────────────────────
# Sheet 2: 類型別分析
# ─────────────────────────────────────────────────────────────────────────────

def build_sheet_types(wb):
    ws = wb.create_sheet("類型別分析")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:J1")
    tc = ws["A1"]
    tc.value = "事業類型別 分析・集計"
    tc.font  = TITLE_FONT
    tc.alignment = CENTER
    tc.fill = header_fill(217, 226, 243)
    ws.row_dimensions[1].height = 32

    # 類型カウント（事業類型1 + 事業類型2 の合計）
    type_counts: dict[str, int] = {}
    type_cases:  dict[str, list] = {}
    for c in CASES:
        for key in ["事業類型1", "事業類型2"]:
            t = c[key]
            type_counts[t] = type_counts.get(t, 0) + 1
            type_cases.setdefault(t, []).append(c["会社名"])

    sorted_types = sorted(type_counts.items(), key=lambda x: -x[1])

    # ── 類型定義表 ──
    ws.merge_cells("A3:J3")
    set_cell(ws, 3, 1, "【事業類型の定義】",
             font=SUB_FONT, fill=FILL_BLUE,
             align=LEFT, border=thin_border())
    ws.row_dimensions[3].height = 22

    def_headers = ["事業類型", "定義・内容"]
    def_widths  = [28, 65]
    for ci, (h, w) in enumerate(zip(def_headers, def_widths), 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
        set_cell(ws, 4, ci, h,
                 font=HDR_FONT, fill=FILL_TEAL,
                 align=WRAP_CENTER, border=thin_border())
    ws.row_dimensions[4].height = 22

    for ri, (tname, tdef) in enumerate(TYPE_DEFINITIONS.items()):
        row = ri + 5
        ws.row_dimensions[row].height = 36
        bg = FILL_GREY if ri % 2 == 0 else FILL_WHITE
        # 類型名（色付き）
        fill = TYPE_COLORS.get(tname, bg)
        f    = TYPE_FONTS.get(tname, BODY_FONT)
        set_cell(ws, row, 1, tname, font=f, fill=fill, align=WRAP_LEFT, border=thin_border())
        # 定義
        set_cell(ws, row, 2, tdef, font=BODY_FONT, fill=bg, align=WRAP_LEFT, border=thin_border())

    # ── 類型別件数集計表 ──
    start_row = 5 + len(TYPE_DEFINITIONS) + 2

    ws.merge_cells(f"A{start_row}:J{start_row}")
    set_cell(ws, start_row, 1, "【類型別 事例件数（延べ数）】",
             font=SUB_FONT, fill=FILL_BLUE,
             align=LEFT, border=thin_border())
    ws.row_dimensions[start_row].height = 22

    cnt_headers = ["事業類型", "件数（延べ）", "割合", "代表的な会社名"]
    cnt_widths  = [28, 14, 10, 60]
    for ci, (h, w) in enumerate(zip(cnt_headers, cnt_widths), 1):
        ws.column_dimensions[get_column_letter(ci)].width = max(
            ws.column_dimensions[get_column_letter(ci)].width, w)
        set_cell(ws, start_row + 1, ci, h,
                 font=HDR_FONT, fill=FILL_NAVY,
                 align=WRAP_CENTER, border=thin_border())
    ws.row_dimensions[start_row + 1].height = 22

    total = sum(type_counts.values())
    for ri, (tname, cnt) in enumerate(sorted_types):
        row = start_row + 2 + ri
        ws.row_dimensions[row].height = 40
        bg = FILL_GREY if ri % 2 == 0 else FILL_WHITE

        fill = TYPE_COLORS.get(tname, bg)
        f    = TYPE_FONTS.get(tname, BODY_FONT)
        set_cell(ws, row, 1, tname, font=f, fill=fill, align=WRAP_LEFT, border=thin_border())

        set_cell(ws, row, 2, cnt,
                 font=Font(name="游ゴシック", bold=True, size=11),
                 fill=bg, align=CENTER, border=thin_border())
        pct = cnt / total
        set_cell(ws, row, 3, pct,
                 font=BODY_FONT, fill=bg, align=CENTER, border=thin_border(),
                 num_fmt="0.0%")
        reps = "、".join(type_cases[tname][:3])
        if len(type_cases[tname]) > 3:
            reps += f" 他{len(type_cases[tname])-3}件"
        set_cell(ws, row, 4, reps, font=BODY_FONT, fill=bg, align=WRAP_LEFT, border=thin_border())

    return ws


# ─────────────────────────────────────────────────────────────────────────────
# Sheet 3: 地域別・時代別分析
# ─────────────────────────────────────────────────────────────────────────────

def build_sheet_region(wb):
    ws = wb.create_sheet("地域別・時代別分析")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:H1")
    tc = ws["A1"]
    tc.value = "地域別・時代別 分析"
    tc.font  = TITLE_FONT
    tc.alignment = CENTER
    tc.fill = header_fill(217, 226, 243)
    ws.row_dimensions[1].height = 32

    # ── 地域別集計 ──
    region_counts: dict[str, int] = {}
    for c in CASES:
        r = REGION_MAP.get(c["都道府県"], "不明")
        region_counts[r] = region_counts.get(r, 0) + 1
    sorted_regions = sorted(region_counts.items(), key=lambda x: -x[1])

    ws.merge_cells("A3:H3")
    set_cell(ws, 3, 1, "【地方区分別 事例件数】",
             font=SUB_FONT, fill=FILL_BLUE, align=LEFT, border=thin_border())
    ws.row_dimensions[3].height = 22

    reg_headers = ["地方区分", "件数", "割合", "都道府県（事例あり）"]
    reg_widths  = [20, 10, 10, 50]
    for ci, (h, w) in enumerate(zip(reg_headers, reg_widths), 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
        set_cell(ws, 4, ci, h,
                 font=HDR_FONT, fill=FILL_NAVY, align=WRAP_CENTER, border=thin_border())
    ws.row_dimensions[4].height = 22

    region_prefs: dict[str, set] = {}
    for c in CASES:
        r = REGION_MAP.get(c["都道府県"], "不明")
        region_prefs.setdefault(r, set()).add(c["都道府県"])

    total = len(CASES)
    reg_fill_colors = [
        header_fill(68, 114, 196), header_fill(84, 130, 53),
        header_fill(197, 90, 17),  header_fill(112, 48, 160),
        header_fill(31, 73, 125),  header_fill(70, 130, 130),
        header_fill(155, 50, 50),
    ]
    for ri, (rname, cnt) in enumerate(sorted_regions):
        row = ri + 5
        ws.row_dimensions[row].height = 30
        bg = FILL_GREY if ri % 2 == 0 else FILL_WHITE
        rfill = reg_fill_colors[ri % len(reg_fill_colors)]
        set_cell(ws, row, 1, rname,
                 font=Font(name="游ゴシック", bold=True, size=10, color="FFFFFF"),
                 fill=rfill, align=LEFT, border=thin_border())
        set_cell(ws, row, 2, cnt,
                 font=Font(name="游ゴシック", bold=True, size=11),
                 fill=bg, align=CENTER, border=thin_border())
        set_cell(ws, row, 3, cnt / total,
                 font=BODY_FONT, fill=bg, align=CENTER, border=thin_border(), num_fmt="0.0%")
        prefs = "・".join(sorted(region_prefs.get(rname, set())))
        set_cell(ws, row, 4, prefs, font=BODY_FONT, fill=bg, align=WRAP_LEFT, border=thin_border())

    # ── 設立年代別集計 ──
    decade_counts: dict[str, int] = {}
    for c in CASES:
        d = f"{(c['設立年'] // 10) * 10}年代"
        decade_counts[d] = decade_counts.get(d, 0) + 1
    sorted_decades = sorted(decade_counts.items())

    start_row = 5 + len(sorted_regions) + 2

    ws.merge_cells(f"A{start_row}:H{start_row}")
    set_cell(ws, start_row, 1, "【設立年代別 事例件数】",
             font=SUB_FONT, fill=FILL_GREEN, align=LEFT, border=thin_border())
    ws.row_dimensions[start_row].height = 22

    dec_headers = ["設立年代", "件数", "割合", "背景・政策的文脈"]
    dec_widths  = [12, 10, 10, 55]
    context_map = {
        "1980年代": "バブル経済期・地方拠点都市法制定前後。先駆的なまちづくり会社誕生の時期。",
        "1990年代": "大店立地法改正・中心市街地活性化法（98年）制定。TMO制度の創設により第三セクター設立が加速。",
        "2000年代": "中心市街地活性化法改正（2006年）、まちづくり三法の見直し。コンパクトシティ政策本格化。",
        "2010年代": "リノベーションまちづくりの台頭。地方創生戦略（2014年）によるエリアマネジメント型の増加。",
        "2020年代": "コロナ禍後の中心市街地再生。デジタル活用・サステナブルまちづくりへの転換期。",
    }
    for ci, (h, w) in enumerate(zip(dec_headers, dec_widths), 1):
        set_cell(ws, start_row + 1, ci, h,
                 font=HDR_FONT, fill=FILL_NAVY, align=WRAP_CENTER, border=thin_border())
    ws.row_dimensions[start_row + 1].height = 22

    dec_fill_colors = [
        header_fill(31, 56, 100),  header_fill(68, 114, 196),
        header_fill(84, 130, 53),  header_fill(197, 90, 17),
        header_fill(112, 48, 160),
    ]
    for ri, (dname, cnt) in enumerate(sorted_decades):
        row = start_row + 2 + ri
        ws.row_dimensions[row].height = 36
        bg = FILL_GREY if ri % 2 == 0 else FILL_WHITE
        dfill = dec_fill_colors[ri % len(dec_fill_colors)]
        set_cell(ws, row, 1, dname,
                 font=Font(name="游ゴシック", bold=True, size=10, color="FFFFFF"),
                 fill=dfill, align=CENTER, border=thin_border())
        set_cell(ws, row, 2, cnt,
                 font=Font(name="游ゴシック", bold=True, size=11),
                 fill=bg, align=CENTER, border=thin_border())
        set_cell(ws, row, 3, cnt / total,
                 font=BODY_FONT, fill=bg, align=CENTER, border=thin_border(), num_fmt="0.0%")
        ctx = context_map.get(dname, "")
        set_cell(ws, row, 4, ctx, font=BODY_FONT, fill=bg, align=WRAP_LEFT, border=thin_border())

    return ws


# ─────────────────────────────────────────────────────────────────────────────
# Sheet 4: 類型化マトリクス
# ─────────────────────────────────────────────────────────────────────────────

def build_sheet_matrix(wb):
    ws = wb.create_sheet("類型化マトリクス")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:I1")
    tc = ws["A1"]
    tc.value = "まちづくり会社 類型化マトリクス（事業領域 × 資本形態）"
    tc.font  = TITLE_FONT
    tc.alignment = CENTER
    tc.fill = header_fill(217, 226, 243)
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:I2")
    sc = ws["A2"]
    sc.value = "縦軸：主たる事業領域　横軸：資本形態（資金調達方式）"
    sc.font  = Font(name="游ゴシック", size=9, italic=True, color="666666")
    sc.alignment = CENTER
    ws.row_dimensions[2].height = 16

    # 類型を「ハード系」「ソフト系」「中間」に大分類
    category_map = {
        "ハード型\n（施設整備・不動産）":  ["不動産活用・リノベーション", "観光・文化施設整備", "市場・マルシェ運営"],
        "ソフト型\n（集客・マネジメント）": ["イベント・集客企画", "エリアマネジメント", "コミュニティスペース運営"],
        "事業支援型\n（創業・テナント）":   ["空き店舗活用・テナントマッチング", "創業支援・インキュベーション"],
    }

    # 資本形態を大分類
    capital_large = {
        "公民連携\n（第三セクター）": ["第三セクター（官民共同）", "第三セクター", "第三セクター（市・民間出資）",
                             "第三セクター（市・商工会議所・民間）", "第三セクター・NPO連携",
                             "第三セクター・民間連携", "第三セクター（商店街・市共同）"],
        "民間主導\n（民間企業・NPO）": ["民間", "民間（リノベーション専門会社）", "NPO法人（民間主体）",
                               "民間NPO→株式会社", "民間・NPO連携"],
        "商業者主導\n（商店街等）":    ["民間主体（商店街振興組合出資）", "商店街振興組合系"],
        "大企業・特殊\n法人型":        ["民間（大企業コンソーシアム）", "鉄道事業者系列"],
    }

    col_labels = list(capital_large.keys())
    row_labels = list(category_map.keys())

    # ヘッダー列幅
    ws.column_dimensions["A"].width = 22
    for ci in range(2, 2 + len(col_labels)):
        ws.column_dimensions[get_column_letter(ci)].width = 28

    # 列ヘッダー
    ws.row_dimensions[4].height = 40
    set_cell(ws, 4, 1, "事業領域 \\ 資本形態",
             font=HDR_FONT, fill=FILL_NAVY, align=WRAP_CENTER, border=thin_border())
    cap_fills = [FILL_BLUE, FILL_GREEN, FILL_ORANGE, FILL_PURPLE]
    for ci, (clab, cfill) in enumerate(zip(col_labels, cap_fills), 2):
        set_cell(ws, 4, ci, clab,
                 font=HDR_FONT, fill=cfill, align=WRAP_CENTER, border=thin_border())

    # 行ヘッダー + セル
    row_fills = [FILL_TEAL, header_fill(68, 114, 196), header_fill(197, 90, 17)]
    for ri, (rlab, rtypes) in enumerate(category_map.items()):
        row = ri + 5
        ws.row_dimensions[row].height = 80
        rfill = row_fills[ri % len(row_fills)]
        set_cell(ws, row, 1, rlab,
                 font=Font(name="游ゴシック", bold=True, size=9, color="FFFFFF"),
                 fill=rfill, align=WRAP_CENTER, border=thin_border())

        for ci, (clab, ctypes) in enumerate(capital_large.items(), 2):
            bg = FILL_GREY if (ri + ci) % 2 == 0 else FILL_WHITE
            matched = [c["会社名"].split("（")[0][:12]
                       for c in CASES
                       if c["事業類型1"] in rtypes or c["事業類型2"] in rtypes
                       if c["資本形態"] in ctypes]
            cell_val = "\n".join(matched) if matched else "－"
            f = BODY_FONT if matched else Font(name="游ゴシック", size=9, color="AAAAAA")
            set_cell(ws, row, ci, cell_val, font=f, fill=bg, align=WRAP_CENTER, border=thin_border())

    # 凡例
    legend_row = 5 + len(category_map) + 2
    ws.merge_cells(f"A{legend_row}:I{legend_row}")
    set_cell(ws, legend_row, 1,
             "※ セル内の会社名は当該領域・資本形態に合致する事例（複数類型を持つ会社は複数セルに出現する場合あり）",
             font=Font(name="游ゴシック", size=8, italic=True, color="666666"),
             align=LEFT)
    ws.row_dimensions[legend_row].height = 18

    return ws


# ─────────────────────────────────────────────────────────────────────────────
# Sheet 5: 成功要因・政策示唆
# ─────────────────────────────────────────────────────────────────────────────

def build_sheet_insights(wb):
    ws = wb.create_sheet("成功要因・政策示唆")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 70

    ws.merge_cells("A1:B1")
    tc = ws["A1"]
    tc.value = "まちづくり会社による商店街活性化の成功要因と政策的示唆"
    tc.font  = TITLE_FONT
    tc.alignment = CENTER
    tc.fill = header_fill(217, 226, 243)
    ws.row_dimensions[1].height = 32

    sections = [
        ("【成功要因】", FILL_BLUE, [
            ("地域資源の活用",
             "地域固有の歴史・文化・産業（黒壁のガラス工芸、西尾の抹茶、伊万里焼、飛騨古川の町並み等）を核に据えた取り組みは、"
             "模倣困難な差別化を生み、観光客・移住者の誘引力が高い。"),
            ("民間経営感覚の導入",
             "黒壁の成功に代表されるように、第三セクターでも民間主導の経営スタイル（利益責任、スピード感、顧客志向）を徹底することが持続性の鍵。"),
            ("権利調整・合意形成の仕組み化",
             "丸亀町の定期借地権活用に代表されるように、断片化した土地・店舗の権利を法的手続きで整理し、面的再開発を可能にする仕組みが不可欠。"),
            ("ソフト×ハードの一体推進",
             "施設整備（ハード）だけでも、イベント（ソフト）だけでも持続しない。両者を一体的に展開する組織・資金調達の設計が重要。"),
            ("担い手の確保と世代継承",
             "草創期のカリスマ的リーダーへの依存から脱却し、次世代の担い手を育成・継承する仕組み（インキュベーション、研修制度等）が長期持続性を左右する。"),
            ("デジタル・データ活用",
             "空き店舗データベースのDX化、SNSを活用したプロモーション、来客データの収集・分析など、デジタル活用が集客・マネジメント効率を向上させる。"),
        ]),
        ("【課題・限界】", FILL_ORANGE, [
            ("財務的持続性",
             "補助金・交付金への依存度が高い組織は、補助終了後に事業継続が困難になるリスクがある。収益事業（駐車場、テナント賃料等）による自立財源の確保が課題。"),
            ("大型郊外商業施設との競争",
             "いずれの事例も郊外ショッピングモールとの集客競争が継続課題。差別化コンセプトの鮮明化と定期的な刷新が求められる。"),
            ("人口減少・高齢化の加速",
             "地方都市では商店街の潜在顧客自体が縮小しており、域外からの集客（観光・移住促進）との組み合わせなしに商業機能だけの維持は困難。"),
            ("後継者・テナント不足",
             "既存店舗の後継者難と新規テナントのミスマッチが空き店舗の慢性化を招く。チャレンジショップ→独立のパイプライン整備が有効だが、定着率に課題。"),
        ]),
        ("【政策的示唆】", FILL_GREEN, [
            ("中活法・エリアマネジメント制度の活用",
             "中心市街地活性化基本計画（中活法）に基づくTMO機能をまちづくり会社に担わせ、補助金・規制緩和をパッケージで提供する枠組みの活用が効果的。"),
            ("民間主導型への移行支援",
             "設立初期は行政出資の第三セクターで支援しつつ、軌道に乗った後は民間へのバトンタッチ（民営化・MBO等）を設計段階から意識する。"),
            ("広域連携・DMO との統合",
             "観光型まちづくり会社はDMO（観光地域づくり法人）との連携・統合により、広域マーケティングと個別地区マネジメントを分担する体制が有効。"),
            ("不動産流動化の法整備活用",
             "定期借地権（丸亀町モデル）やリノベーション促進のための固定資産税優遇など、既存法制度を組み合わせた不動産流動化支援が面的再開発を促進する。"),
            ("評価・横展開の仕組み",
             "国交省・経産省・総務省が各々認定・表彰する先進事例を体系化し、KPI設定・効果測定・横展開のプラットフォームを整備することで学習コストを低減する。"),
        ]),
    ]

    cur_row = 3
    for sec_title, sec_fill, items in sections:
        ws.merge_cells(f"A{cur_row}:B{cur_row}")
        set_cell(ws, cur_row, 1, sec_title,
                 font=Font(name="游ゴシック", bold=True, size=11, color="FFFFFF"),
                 fill=sec_fill, align=LEFT, border=thin_border())
        ws.row_dimensions[cur_row].height = 24
        cur_row += 1

        for item_title, item_body in items:
            ws.row_dimensions[cur_row].height = 52
            bg = FILL_GREY if cur_row % 2 == 0 else FILL_WHITE
            set_cell(ws, cur_row, 1, item_title,
                     font=Font(name="游ゴシック", bold=True, size=9, color="1F3864"),
                     fill=header_fill(235, 241, 251), align=WRAP_LEFT, border=thin_border())
            set_cell(ws, cur_row, 2, item_body,
                     font=Font(name="游明朝", size=9), fill=bg,
                     align=WRAP_LEFT, border=thin_border())
            cur_row += 1

        cur_row += 1  # セクション間の空白行

    return ws


# ─────────────────────────────────────────────────────────────────────────────
# メイン
# ─────────────────────────────────────────────────────────────────────────────

def main():
    wb = openpyxl.Workbook()
    # デフォルトシートを削除
    wb.remove(wb.active)

    build_sheet_cases(wb)
    build_sheet_types(wb)
    build_sheet_region(wb)
    build_sheet_matrix(wb)
    build_sheet_insights(wb)

    # シートタブの色設定
    tab_colors = {
        "事例一覧":         "1F3864",
        "類型別分析":       "4472C4",
        "地域別・時代別分析": "548235",
        "類型化マトリクス":  "7030A0",
        "成功要因・政策示唆": "C55A11",
    }
    for sname, color in tab_colors.items():
        if sname in wb.sheetnames:
            wb[sname].sheet_properties.tabColor = color

    out_path = "/home/user/Claude/まちづくり会社_商店街活性化事例_類型化.xlsx"
    wb.save(out_path)
    print(f"saved → {out_path}")


if __name__ == "__main__":
    main()
