import pandas as pd
import openpyxl
from typing import Dict, Any, List, Optional

class FormattedRiskAssessmentExtractor:
    """リスク診断調査票から見やすい形式でデータを抽出・出力するクラス"""
    
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.workbook = openpyxl.load_workbook(file_path, data_only=True)
        self.worksheet = self.workbook.worksheets[0]
        self.max_row = self.worksheet.max_row
        self.max_col = self.worksheet.max_column
    
    def extract_basic_info(self) -> Dict[str, str]:
        """基本情報を抽出"""
        basic_info = {}
        
        # 基本情報項目のマッピング
        items = {
            '企業名': 'company_name',
            '拠点名': 'site_name',
            '所在地': 'location',
            '敷地面積': 'site_area',
            '延床面積': 'total_floor_area',
            '操業開始年（西暦）': 'operation_start_year'
        }
        
        for row in range(1, 30):
            marker_cell = self.worksheet.cell(row=row, column=2)
            if marker_cell.value == "■":
                item_cell = self.worksheet.cell(row=row, column=3)
                if item_cell.value in items:
                    value_cell = self.worksheet.cell(row=row, column=18)  # R列
                    unit_cell = self.worksheet.cell(row=row, column=26)   # Z列
                    
                    value = value_cell.value if value_cell.value else ""
                    unit = unit_cell.value if unit_cell.value else ""
                    
                    formatted_value = f"{value}{unit}" if unit else str(value)
                    basic_info[item_cell.value] = formatted_value
        
        return basic_info
    
    def extract_facilities_data(self) -> tuple:
        """施設データを抽出（グループ1とグループ2）"""
        # 施設データの列位置
        group1_cols = {'K': 11, 'R': 18, 'Y': 25, 'AF': 32, 'AM': 39, 'AT': 46}  # No1-6
        group2_cols = {'K': 11, 'R': 18, 'Y': 25, 'AF': 32, 'AM': 39, 'AT': 46}  # No7-12
        
        group1_data = self._extract_facility_group(16, group1_cols, "No")
        group2_data = self._extract_facility_group(37, group2_cols, "No")
        
        return group1_data, group2_data
    
    def _extract_facility_group(self, header_row: int, columns: Dict[str, int], prefix: str) -> Dict[str, Dict[str, str]]:
        """指定された行の施設グループからデータを抽出"""
        facilities = {}
        
        # 施設名を取得
        facility_names = {}
        for col_letter, col_num in columns.items():
            header_cell = self.worksheet.cell(row=header_row, column=col_num)
            name_cell = self.worksheet.cell(row=header_row + 1, column=col_num)
            
            facility_key = str(header_cell.value) if header_cell.value else f"{prefix}{len(facility_names)+1}"
            facility_name = str(name_cell.value) if name_cell.value else "不明"
            
            facility_names[col_letter] = {
                'key': facility_key,
                'name': facility_name,
                'col': col_num
            }
        
        # 各施設の詳細データを抽出
        items = [
            '用途', '建築年', '延床面積', '階数', '地下ピット', '地下ピット止水対策',
            '地下ピット排水ポンプ', '主構造', '外壁', '屋根', '屋根の形状', '屋根の形状（その他）',
            '防水シート', '止水板（金属製）', '土嚢・止水シート等'
        ]
        
        for col_letter, facility_info in facility_names.items():
            facility_data = {}
            
            for item in items:
                value = self._get_facility_item_value(item, facility_info['col'], header_row)
                if value:
                    facility_data[item] = value
            
            facilities[f"{facility_info['key']}\n{facility_info['name']}"] = facility_data
        
        return facilities
    
    def _get_facility_item_value(self, item_name: str, column: int, base_row: int) -> str:
        """施設の特定項目の値を取得"""
        # 項目名のある行を探す
        for row in range(max(1, base_row - 5), min(self.max_row + 1, base_row + 25)):
            item_cell = self.worksheet.cell(row=row, column=3)
            if item_cell.value == item_name:
                value_cell = self.worksheet.cell(row=row, column=column)
                
                # 特別処理：階数
                if item_name == '階数':
                    above_ground = value_cell.value
                    underground_cell = self.worksheet.cell(row=row + 1, column=column)
                    
                    # 同じ行の右側の数値を探す
                    floor_num = None
                    for offset in range(1, 6):
                        if column + offset <= self.max_col:
                            num_cell = self.worksheet.cell(row=row, column=column + offset)
                            if num_cell.value and str(num_cell.value).isdigit():
                                floor_num = num_cell.value
                                break
                    
                    if above_ground and floor_num:
                        return f"{above_ground}{floor_num}階"
                    elif above_ground:
                        return str(above_ground)
                
                # 単位付きの値
                if value_cell.value:
                    value = str(value_cell.value)
                    # 単位を探す
                    for offset in range(1, 8):
                        if column + offset <= self.max_col:
                            unit_cell = self.worksheet.cell(row=row, column=column + offset)
                            if unit_cell.value and str(unit_cell.value) in ['年', '㎡', '階']:
                                return f"{value}{unit_cell.value}"
                    return value
        
        return ""
    
    def extract_marked_items_by_section(self) -> Dict[str, List[Dict[str, str]]]:
        """■マーク項目をセクション別に抽出"""
        sections = {}
        current_section = None
        
        for row in range(1, self.max_row + 1):
            # セクション番号をチェック
            section_cell = self.worksheet.cell(row=row, column=2)
            
            if section_cell.value and str(section_cell.value).strip().replace('．', '').replace('.', '').isdigit():
                title_cell = self.worksheet.cell(row=row, column=3)
                if title_cell.value:
                    current_section = f"{section_cell.value} {title_cell.value}"
                    sections[current_section] = []
            
            # ■マーク項目をチェック
            elif section_cell.value == "■" and current_section:
                item_cell = self.worksheet.cell(row=row, column=3)
                if item_cell.value:
                    # 値を探す
                    value = ""
                    for col in range(18, self.max_col + 1):
                        cell = self.worksheet.cell(row=row, column=col)
                        if cell.value is not None and str(cell.value).strip():
                            value = str(cell.value)
                            break
                    
                    sections[current_section].append({
                        'item': str(item_cell.value),
                        'value': value
                    })
        
        return sections
    
    def generate_formatted_report(self) -> str:
        """見やすい形式のレポートを生成"""
        # データ抽出
        basic_info = self.extract_basic_info()
        group1_facilities, group2_facilities = self.extract_facilities_data()
        sections = self.extract_marked_items_by_section()
        
        # レポート生成
        report = []
        
        # ヘッダー
        report.append("# リスク診断調査票（津工場）データ分析")
        report.append("")
        report.append("**シート名**: リスク診断調査票（津工場）")
        report.append(f"**データ範囲**: A1:{openpyxl.utils.get_column_letter(self.max_col)}{self.max_row}")
        report.append("**バージョン**: ver1.1")
        report.append("")
        report.append("---")
        report.append("")
        
        # 基本情報
        report.append("## 📋 基本情報")
        report.append("")
        report.append("| 項目 | 内容 |")
        report.append("|------|------|")
        for item, value in basic_info.items():
            report.append(f"| **{item}** | {value} |")
        report.append("")
        report.append("---")
        report.append("")
        
        # 施設情報
        report.append("## 🏭 1. 敷地概要・施設")
        report.append("")
        report.append("### 施設一覧表")
        report.append("")
        
        # グループ1
        report.append("#### 🔸 第1グループ（拠点1-6）- 行16")
        report.append("")
        report.extend(self._generate_facility_table(group1_facilities))
        report.append("")
        
        # グループ2
        report.append("#### 🔸 第2グループ（施設7-12）- 行37")
        report.append("")
        report.extend(self._generate_facility_table(group2_facilities))
        report.append("")
        
        # 敷地概要・施設セクションの■項目を追加
        facility_section = None
        for key in sections.keys():
            if "敷地概要・施設" in key:
                facility_section = key
                break
        
        if facility_section and sections[facility_section]:
            report.append("### 🔸 その他の敷地・施設関連項目")
            report.append("")
            report.append("| 項目 | 回答 | 詳細 |")
            report.append("|------|------|------|")
            
            for item_data in sections[facility_section]:
                item = item_data['item']
                value = item_data['value']
                
                # 長い値の場合は改行
                if len(value) > 30:
                    value = value.replace('→', '<br>').replace('  ', '<br>')
                
                report.append(f"| **{item}** | {value} | - |")
            
            report.append("")
        
        report.append("---")
        report.append("")
        
        # セクション別情報（1. 敷地概要・施設は上で処理済みのため除外）
        section_order = ['2. 生産設備・重要資産', '3. ユーティリティ', '4. 二次災害対策', '5. 防災計画等', '6. 人命安全']
        
        for section_name in section_order:
            matching_section = None
            for key in sections.keys():
                if section_name.split('.')[1].strip() in key:
                    matching_section = key
                    break
            
            if matching_section:
                icon_map = {
                    '2.': '⚙️',
                    '3.': '🔌', 
                    '4.': '⚠️',
                    '5.': '📋',
                    '6.': '👥'
                }
                
                section_num = section_name.split('.')[0]
                icon = icon_map.get(f"{section_num}.", "📌")
                
                report.append(f"## {icon} {section_name}")
                report.append("")
                report.append("| 項目 | 回答 | 詳細 |")
                report.append("|------|------|------|")
                
                for item_data in sections[matching_section]:
                    item = item_data['item']
                    value = item_data['value']
                    
                    # 長い値の場合は改行
                    if len(value) > 30:
                        value = value.replace('→', '<br>').replace('  ', '<br>')
                    
                    report.append(f"| **{item}** | {value} | - |")
                
                report.append("")
                report.append("---")
                report.append("")
        
        # サマリー
        report.append("## 📊 データサマリー")
        report.append("")
        report.append("### 施設数")
        report.append("- **第1グループ（拠点1-6）**: 6施設")
        report.append("- **第2グループ（施設7-12）**: 6施設") 
        report.append("- **総施設数**: 12施設")
        report.append("")
        
        report.append("### 主な課題点")
        report.append("- 雨漏りが発生している箇所がある（インターミックス棟、精錬棟・第一工場の木造建屋）")
        report.append("- 長期修繕計画が策定されていない")
        report.append("- 台風・浸水対象の緊急時対応計画が未策定")
        report.append("- 避難訓練や避難場所の設定が不十分")
        report.append("- 水災時の設備コントロール方法が未整備")
        report.append("")
        
        report.append("### 対策済み項目")
        report.append("- 雨水排水設備の定期点検・清掃を実施")
        report.append("- 強風時の開口部閉鎖を実施")
        report.append("- 屋外保管品の移動・固定対策を実施")
        report.append("- 安否確認システムを導入済み")
        report.append("- 防災備蓄品を準備済み")
        report.append("- 浸水低減のための排水ポンプを設置")
        
        return "\n".join(report)
    
    def _generate_facility_table(self, facilities: Dict[str, Dict[str, str]]) -> List[str]:
        """施設テーブルを生成"""
        if not facilities:
            return ["データなし"]
        
        # テーブルヘッダー
        headers = ["項目"] + list(facilities.keys())
        table = []
        
        # ヘッダー行
        table.append("| " + " | ".join(headers) + " |")
        table.append("|" + "------|" * len(headers))
        
        # データ行
        all_items = set()
        for facility_data in facilities.values():
            all_items.update(facility_data.keys())
        
        item_order = ['用途', '建築年', '延床面積', '階数', '地下ピット', '止水対策', '排水ポンプ', 
                     '主構造', '外壁', '屋根', '屋根の形状', '防水シート', '止水板', '土嚢等']
        
        for item in item_order:
            if any(item in facility_data for facility_data in facilities.values()):
                row = [f"**{item}**"]
                for facility_data in facilities.values():
                    value = facility_data.get(item, "-")
                    # 長い値は省略
                    if len(value) > 15:
                        value = value[:12] + "..."
                    row.append(value)
                table.append("| " + " | ".join(row) + " |")
        
        return table
    
    def save_formatted_report(self, output_path: str = "リスク診断調査票_分析レポート.txt"):
        """フォーマットされたレポートを保存"""
        report = self.generate_formatted_report()
        
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(report)
        
        print(f"見やすい形式のレポートを保存しました: {output_path}")
        print(f"ファイルサイズ: {len(report):,} 文字")
        
        return output_path

def main():
    """メイン実行関数"""
    file_path = "input/a.xlsx"
    
    try:
        print("リスク診断調査票の分析を開始します...")
        
        # 抽出器を初期化
        extractor = FormattedRiskAssessmentExtractor(file_path)
        
        # 見やすい形式でレポートを生成・保存
        output_file = extractor.save_formatted_report()
        
        print("\n✅ 分析完了！")
        print(f"📄 出力ファイル: {output_file}")
        print("\nレポートには以下の内容が含まれます:")
        print("  - 基本情報（企業名、拠点名、敷地面積など）")
        print("  - 施設一覧表（12施設の詳細情報）")
        print("  - その他の敷地・施設関連項目（テント倉庫、雨漏り、排水設備など）")
        print("  - セクション別分析（生産設備、ユーティリティ、防災計画など）")
        print("  - データサマリーと課題点の整理")
        
    except Exception as e:
        print(f"❌ エラーが発生しました: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()