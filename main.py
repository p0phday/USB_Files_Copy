#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
实时监控外置 U 盘并自动备份 Office 文件（PPT/Word/Excel）
改进：
- 更智能地判断驱动器类型（区分可移动U盘与本地固定磁盘）
- 增加配置选项：是否也监控本地固定盘（默认为 False）
"""
import os
import sys
import shutil
import logging
from datetime import datetime
from pathlib import Path
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
import psutil
import time

# ===== CONFIG（配置区：按需修改） =====
# 备份到本地的根目录（会在此目录下按驱动器建立子目录）
BACKUP_DIR = r"C:\Users\cry0l1t3\Documents\Office_Backup"
# 日志文件
LOG_FILE = os.path.join(BACKUP_DIR, "backup.log")
# 扫描间隔（秒）：用于检测插入/拔出 U 盘
SCAN_INTERVAL = 5

# 要备份的文件扩展名（统一小写）
TARGET_EXTENSIONS = (
    '.ppt', '.pptx',      # PowerPoint
    '.doc', '.docx',      # Word
    '.xls', '.xlsx', '.xlsm'  # Excel（含宏）
)

# 是否也监控“固定磁盘”（本地硬盘）；默认 False：只监控可移动盘（U 盘）
MONITOR_FIXED_DRIVES = False

# 可选：只监控指定卷标（卷标匹配时即使是固定盘也可被监控）
# 如果留空则不启用该过滤
TARGET_VOLUME_LABEL = ""  # 例如 "MY_USB" 或 "KINGSTON"

# ===== 日志设置（默认同时输出到文件和控制台） =====
os.makedirs(BACKUP_DIR, exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE, encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# ===== 工具函数 =====

def _get_drive_type_windows(drive_root):
    """
    Windows 下使用 GetDriveTypeW 判断驱动器类型。
    返回整数：
      0 DRIVE_UNKNOWN
      1 DRIVE_NO_ROOT_DIR
      2 DRIVE_REMOVABLE (软盘或可移动媒体，通常 USB)
      3 DRIVE_FIXED     (固定磁盘)
      4 DRIVE_REMOTE    (网络驱动器)
      5 DRIVE_CDROM
      6 DRIVE_RAMDISK
    drive_root 示例： "E:\\" 或 "E:"
    """
    try:
        import ctypes
        GetDriveTypeW = ctypes.windll.kernel32.GetDriveTypeW
        # 确保以形如 "E:\\" 的形式传入
        root = drive_root if drive_root.endswith("\\") else drive_root + "\\"
        return GetDriveTypeW(root)
    except Exception as e:
        logger.debug(f"GetDriveTypeW failed: {e}")
        return 0

def _get_volume_label_windows(drive_root):
    """
    返回驱动器的卷标（不包含路径分隔），失败返回空字符串。
    drive_root 示例： 'E:\\'
    """
    try:
        import ctypes
        volume_name_buf = ctypes.create_unicode_buffer(1024)
        file_system_name_buf = ctypes.create_unicode_buffer(1024)
        serial_number = ctypes.c_ulong()
        max_component_len = ctypes.c_ulong()
        file_system_flags = ctypes.c_ulong()
        GetVolumeInformationW = ctypes.windll.kernel32.GetVolumeInformationW
        res = GetVolumeInformationW(
            ctypes.c_wchar_p(drive_root),
            volume_name_buf,
            ctypes.sizeof(volume_name_buf),
            ctypes.byref(serial_number),
            ctypes.byref(max_component_len),
            ctypes.byref(file_system_flags),
            file_system_name_buf,
            ctypes.sizeof(file_system_name_buf)
        )
        if res:
            return volume_name_buf.value or ""
    except Exception as e:
        logger.debug(f"GetVolumeInformationW failed for {drive_root}: {e}")
    return ""

def get_usb_drives():
    """
    更智能地检测“可监控”的驱动器：
    - Windows 上使用 GetDriveTypeW 判断驱动器类型，默认仅包含 DRIVE_REMOVABLE（可移动盘）。
    - 如果 MONITOR_FIXED_DRIVES=True，则也会包含 DRIVE_FIXED（本地固定盘）。
    - 如果设置了 TARGET_VOLUME_LABEL，则只有卷标匹配的驱动器才会被包含（对固定盘很有用）。
    返回字典：{drive_letter: partition_info}
    """
    usb_drives = {}
    try:
        for partition in psutil.disk_partitions(all=False):
            if sys.platform == 'win32':
                device = partition.device  # e.g. 'E:\\'
                if not device:
                    continue
                drive_letter = device.split(':')[0]
                drive_root = f"{drive_letter}:\\"  # e.g. 'E:\'
                dtype = _get_drive_type_windows(drive_root)
                # dtype == 2: removable, dtype == 3: fixed
                is_removable = (dtype == 2)
                is_fixed = (dtype == 3)
                # 获取卷标（用于 TARGET_VOLUME_LABEL 匹配）
                vol_label = _get_volume_label_windows(drive_root).strip()
                # 决策逻辑：
                # - 首选可移动盘（is_removable）
                # - 如果允许监控固定盘且该盘为固定盘，则也包含
                # - 如果 TARGET_VOLUME_LABEL 设置，则仅当卷标匹配时包含（覆盖上面规则）
                include = False
                if TARGET_VOLUME_LABEL:
                    if vol_label and vol_label.lower() == TARGET_VOLUME_LABEL.lower():
                        include = True
                else:
                    if is_removable:
                        include = True
                    elif MONITOR_FIXED_DRIVES and is_fixed:
                        include = True
                if include:
                    usb_drives[drive_letter] = partition
                    logger.debug(f"Include drive {drive_letter}: type={dtype}, label='{vol_label}'")
                else:
                    logger.debug(f"Skip drive {drive_letter}: type={dtype}, label='{vol_label}'")
            else:
                # 非 Windows 平台：使用挂载点简单判断（/media 或 /mnt）
                if '/media' in partition.mountpoint or '/mnt' in partition.mountpoint:
                    usb_drives[partition.mountpoint] = partition
    except Exception as e:
        logger.error(f"Error detecting drives: {e}")
    return usb_drives

# ===== 以下代码保持不变（事件处理、备份逻辑等） =====
def should_backup_file(filepath):
    """
    判断给定路径是否需要备份（依据扩展名）。
    接受完整路径或文件名字符串。
    """
    ext = os.path.splitext(filepath)[1].lower()
    return ext in TARGET_EXTENSIONS

def backup_file(source_path, drive_letter=None):
    """
    把单个文件备份到 BACKUP_DIR 下：
    - 保持原有子目录结构（相对驱动器根路径）
    - 在文件名前添加时间戳，避免覆盖
    参数：
      source_path: 源文件绝对路径
      drive_letter: Windows 下的盘符字母（例如 'E'），用于计算相对路径
    返回 True/False 表示是否成功
    """
    try:
        if not os.path.exists(source_path):
            logger.warning(f"File not found: {source_path}")
            return False

        filename = os.path.basename(source_path)
        file_size = os.path.getsize(source_path)
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')

        # 计算相对路径：去掉盘符根路径，保留子目录结构
        if sys.platform == 'win32' and drive_letter:
            # 将 'E:\dir\file' -> 'dir\file'
            prefix = f"{drive_letter}:\\"
            relative_path = source_path[len(prefix):] if source_path.lower().startswith(prefix.lower()) else os.path.basename(source_path)
        else:
            # 非 Windows：将挂载点后的相对路径
            # 尝试按最短匹配去掉前缀
            relative_path = source_path.lstrip(os.sep)

        relative_dir = os.path.dirname(relative_path)
        dest_folder = os.path.join(BACKUP_DIR, f"Drive_{drive_letter or 'USB'}", relative_dir)
        os.makedirs(dest_folder, exist_ok=True)

        dest_file = os.path.join(dest_folder, f"{timestamp}_{filename}")

        # copy2 保留元数据（时间等）
        shutil.copy2(source_path, dest_file)
        logger.info(f"Backed up: {filename} ({file_size} bytes) -> {dest_file}")
        return True

    except PermissionError:
        logger.error(f"Permission denied: {source_path}")
        return False
    except Exception as e:
        logger.error(f"Error backing up {source_path}: {e}")
        return False

class USBFileHandler(FileSystemEventHandler):
    """
    当监控的驱动器上文件被创建/修改时触发。
    目前仅在创建事件上自动备份，修改事件可以按需开启（注释里说明）。
    """
    def __init__(self, drive_letter):
        self.drive_letter = drive_letter

    def on_created(self, event):
        # event.is_directory 表示是否为文件夹
        if not event.is_directory:
            if should_backup_file(event.src_path):
                logger.debug(f"File created event: {event.src_path}")
                # 新文件创建时直接备份
                backup_file(event.src_path, self.drive_letter)

    def on_modified(self, event):
        # 可选：对修改事件触发备份（目前默认不自动备份修改）
        if not event.is_directory:
            if should_backup_file(event.src_path):
                logger.debug(f"File modified event: {event.src_path}")
                # 如果想在每次修改时也备份，取消下面注释：
                # backup_file(event.src_path, self.drive_letter)

def initial_scan_drive(drive_path, drive_letter):
    """
    对新发现的驱动器做一次递归扫描，备份盘内已有的目标文件。
    drive_path: Windows 如 'E:\\'，Unix/Mac 为挂载点路径
    drive_letter: Windows 下盘符字母（例如 'E'）
    """
    logger.info(f"Initial scan of drive {drive_letter}: {drive_path}")
    file_count = 0
    try:
        for root, dirs, files in os.walk(drive_path):
            for filename in files:
                if should_backup_file(filename):
                    filepath = os.path.join(root, filename)
                    if backup_file(filepath, drive_letter):
                        file_count += 1
        if file_count > 0:
            logger.info(f"Initial scan complete: found {file_count} files on drive {drive_letter}")
    except PermissionError:
        logger.warning(f"Permission denied scanning drive {drive_letter}")
    except Exception as e:
        logger.error(f"Error scanning drive {drive_letter}: {e}")

def start_monitoring():
    """
    主循环：
    - 定期检测当前系统上的驱动器（get_usb_drives）
    - 对新插入的驱动器启动 watchdog 实时监控
    - 对拔出的驱动器停止监控
    """
    logger.info("=" * 60)
    logger.info("USB Drive Auto Backup Service Started")
    logger.info(f"Backup Directory: {BACKUP_DIR}")
    logger.info(f"Target Extensions: {', '.join(TARGET_EXTENSIONS)}")
    logger.info(f"Monitor fixed drives: {MONITOR_FIXED_DRIVES}")
    if TARGET_VOLUME_LABEL:
        logger.info(f"Target volume label filter: {TARGET_VOLUME_LABEL}")
    logger.info("=" * 60)

    observers = {}       # {drive_letter: Observer 实例}
    observed_drives = set()

    try:
        while True:
            current_drives = get_usb_drives()

            # 启动对新驱动器的监听
            for drive_letter, partition in current_drives.items():
                if drive_letter not in observed_drives:
                    # drive_path 在 Windows 下形如 'E:\\'
                    drive_path = partition.mountpoint if sys.platform != 'win32' else f"{drive_letter}:\\"
                    logger.info(f"Drive detected and included: {drive_letter} ({partition.fstype})")

                    # 先做一次初始扫描，备份已有文件
                    initial_scan_drive(drive_path, drive_letter)

                    # 然后启动 watchdog 实时监控（递归）
                    try:
                        event_handler = USBFileHandler(drive_letter)
                        observer = Observer()
                        observer.schedule(event_handler, drive_path, recursive=True)
                        observer.start()
                        observers[drive_letter] = observer
                        observed_drives.add(drive_letter)
                        logger.info(f"Started monitoring drive {drive_letter}")
                    except Exception as e:
                        logger.error(f"Failed to start monitoring drive {drive_letter}: {e}")

            # 停止对已移除驱动器的监听
            removed_drives = observed_drives - set(current_drives.keys())
            for drive_letter in removed_drives:
                observer = observers.get(drive_letter)
                if observer:
                    observer.stop()
                    observer.join()
                    del observers[drive_letter]
                observed_drives.discard(drive_letter)
                logger.info(f"Drive {drive_letter} removed, stopped monitoring")

            time.sleep(SCAN_INTERVAL)

    except KeyboardInterrupt:
        # 按 Ctrl+C 手动停止时的清理
        logger.info("Shutting down...")
        for observer in observers.values():
            observer.stop()
            observer.join()
        logger.info("Service stopped")
    except Exception as e:
        logger.error(f"Fatal error: {e}")

# ===== 脚本入口 =====
if __name__ == '__main__':
    start_monitoring()
