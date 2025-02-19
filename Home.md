`
import win32com.client
import os
import logging
from pathlib import Path
import time

def setup_logging():
    """ログ設定を初期化します"""
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.StreamHandler(),
            logging.FileHandler('pptx_merge.log')
        ]
    )

def get_file_size_mb(file_path: str) -> float:
    """
    ファイルサイズをMB単位で返します。
    
    Args:
        file_path (str): ファイルパス
    
    Returns:
        float: ファイルサイズ（MB）
    """
    size_bytes = os.path.getsize(file_path)
    return size_bytes / (1024 * 1024)

def process_shapes_in_slide(slide):
    """
    スライド内のすべてのシェイプを処理します。
    
    Args:
        slide: PowerPointのスライドオブジェクト
    """
    for shape in slide.Shapes:
        if shape.Type == 13:  # msoPicture = 13 (画像の場合)
            try:
                if hasattr(shape.PictureFormat, 'Resolution'):
                    shape.PictureFormat.Resolution = 220
            except:
                pass

def add_footer_to_slide(slide, filename: str):
    """
    スライドにフッターを追加します。
    
    Args:
        slide: PowerPointのスライドオブジェクト
        filename: フッターに表示するファイル名
    """
    try:
        # スライドの高さを取得（ポイント単位）
        slide_height = slide.Parent.PageSetup.SlideHeight
        
        # フッターを追加
        footer = slide.Shapes.AddTextbox(
            Orientation=1,  # msoTextOrientationHorizontal
            Left=20,        # 左端から20ポイント
            Top=slide_height - 40,  # 下端から40ポイント
            Width=slide.Parent.PageSetup.SlideWidth - 40,  # スライド幅 - 40ポイント
            Height=30       # 高さ30ポイント
        )
        
        # テキストを設定
        text_frame = footer.TextFrame
        text_frame.TextRange.Text = f"Source: {Path(filename).name}"
        text_frame.TextRange.Font.Size = 10
        text_frame.TextRange.Font.Name = "Arial"
        text_frame.TextRange.Font.Color.RGB = 0x808080  # グレー色
    except Exception as e:
        logging.warning(f"Failed to add footer: {str(e)}")

def add_section_slide(presentation, directory_name: str):
    """
    ディレクトリ名を表示するセクションスライドを追加します。
    
    Args:
        presentation: PowerPointプレゼンテーションオブジェクト
        directory_name (str): 表示するディレクトリ名
    """
    try:
        # 白紙のスライドを追加（レイアウト11 = 白紙）
        slide = presentation.Slides.Add(
            presentation.Slides.Count + 1,  # インデックス
            12  # レイアウトタイプ（11 = 白紙）
        )
        
        # スライドのサイズを取得
        slide_width = presentation.PageSetup.SlideWidth
        slide_height = presentation.PageSetup.SlideHeight
        
        # 中央に大きなテキストボックスを追加
        text_box = slide.Shapes.AddTextbox(
            Orientation=1,  # msoTextOrientationHorizontal
            Left=(slide_width - 600) / 2,  # スライドの中央に配置
            Top=(slide_height - 100) / 2,  # スライドの中央に配置
            Width=600,
            Height=100
        )
        
        # テキストを設定
        text_frame = text_box.TextFrame
        text_frame.TextRange.Text = f"Section: {directory_name}"
        text_frame.TextRange.Font.Size = 40
        text_frame.TextRange.Font.Name = "Arial"
        text_frame.TextRange.Font.Bold = -1  # True
        
        # テキストを中央揃え
        text_frame.TextRange.ParagraphFormat.Alignment = 2  # Center
        # 垂直方向も中央揃え
        text_frame.VerticalAnchor = 3  # msoAnchorMiddle
        
        logging.info(f"Added section slide for directory: {directory_name}")
    except Exception as e:
        logging.warning(f"Failed to add section slide: {str(e)}")

def merge_presentations_from_list(file_list_path: str, output_path: str):
    """
    テキストファイルに記載されたPowerPointファイルを1つにマージします。
    
    Args:
        file_list_path (str): PowerPointファイルパスが記載されたテキストファイルのパス
        output_path (str): 出力するPowerPointファイルのパス
    """
    ppt = None
    try:
        # PowerPointアプリケーションを起動
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        ppt.Visible = True
        
        # 新しいプレゼンテーションを作成
        merged_pptx = ppt.Presentations.Add()
        
        # ファイルリストを読み込み
        with open(file_list_path, 'r', encoding='utf-8') as f:
            file_paths = [line.strip() for line in f if line.strip()]
        
        total_files = len(file_paths)
        logging.info(f"Found {total_files} PowerPoint files to process")
        
        # 前のディレクトリパスを保持する変数
        previous_dir = None
        
        # 各ファイルを処理
        for i, file_path in enumerate(file_paths, 1):
            if not file_path.lower().endswith('.pptx'):
                logging.warning(f"Skipping non-PPTX file: {file_path}")
                continue
                
            if not os.path.exists(file_path):
                logging.error(f"File not found: {file_path}")
                continue
                
            if os.path.abspath(file_path) == os.path.abspath(output_path):
                logging.warning(f"Skipping output file: {file_path}")
                continue
            
            # 現在のディレクトリパスを取得
            current_dir = os.path.dirname(os.path.abspath(file_path))
            
            # ディレクトリが変わった場合、セクションスライドを追加
            if current_dir != previous_dir:
                dir_name = os.path.basename(current_dir) or current_dir
                add_section_slide(merged_pptx, dir_name)
                previous_dir = current_dir
            
            current_size = get_file_size_mb(file_path)
            logging.info(f"Processing {i}/{total_files}: {file_path} (Size: {current_size:.2f} MB)")
            
            try:
                # プレゼンテーションを開く
                source_pptx = ppt.Presentations.Open(
                    os.path.abspath(file_path),
                    ReadOnly=True,
                    Untitled=False,
                    WithWindow=False
                )
                
                # 元のスライド数を記録
                original_slide_count = merged_pptx.Slides.Count
                
                # すべてのスライドを選択してコピー
                for slide_idx, slide in enumerate(source_pptx.Slides, 1):
                    slide.Copy()
                    # マージ先の最後にペースト
                    merged_pptx.Slides.Paste()
                    # 最後に追加されたスライドにフッターを追加
                    new_slide = merged_pptx.Slides(original_slide_count + slide_idx)
                    # 新しいスライドのシェイプを処理
                    process_shapes_in_slide(new_slide)
                    # フッターを追加
                    add_footer_to_slide(new_slide, file_path)
                
                # ソースファイルを閉じる
                source_pptx.Close()
                
                # 現在の進捗状況とファイルサイズを確認
                merged_pptx.SaveAs(os.path.abspath(output_path))
                merged_size = get_file_size_mb(output_path)
                logging.info(f"Current merged file size: {merged_size:.2f} MB")
                
                # ファイルサイズが大きくなりすぎた場合は警告
                if merged_size > 500:
                    logging.warning(f"Warning: File size exceeds 500MB!")
                
                logging.info(f"Successfully processed: {file_path}")
                
            except Exception as e:
                logging.error(f"Error processing {file_path}: {str(e)}")
                continue
        
        # マージしたプレゼンテーションを保存
        merged_pptx.SaveAs(os.path.abspath(output_path))
        
        final_size = get_file_size_mb(output_path)
        logging.info(f"Final merged presentation saved as: {output_path}")
        logging.info(f"Final file size: {final_size:.2f} MB")
        
        merged_pptx.Close()
        
    except Exception as e:
        logging.error(f"Error during merge process: {str(e)}")
        raise
        
    finally:
        if ppt:
            try:
                ppt.Quit()
            except:
                pass

if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description="PowerPoint merge and compress tool")
    parser.add_argument("file_list", help="Text file containing PowerPoint file paths")
    parser.add_argument("output", help="Output PowerPoint file path")
    
    args = parser.parse_args()
    
    setup_logging()
    merge_presentations_from_list(args.file_list, args.output)
`