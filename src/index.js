#!/usr/bin/env node

/**
 * 批量重命名工具
 *
 * 功能：将文件名以 @ 符号分隔，取最后一段作为新文件名
 * 使用方式：bun run src/index.js <源文件夹名称>
 */

import fs from "fs/promises";
import path from "path";
import ExcelJS from "exceljs";

// ============================================
// 核心函数
// ============================================

/**
 * 解析新文件名
 * 以 @ 符号分隔，取最后一段作为新文件名
 * 如果 @ 在末尾导致最后一段为空，则保持原名
 *
 * @param {string} filename - 原始文件名
 * @returns {string} 新文件名
 */
function parseNewFileName(filename) {
  const parts = filename.split("@");

  // 只有一段，说明没有 @，保持原名
  if (parts.length === 1) {
    return filename;
  }

  // 取最后一段
  const newName = parts[parts.length - 1];

  // 如果为空（@ 在末尾），保持原名
  if (!newName || newName.trim() === "") {
    return filename;
  }

  return newName;
}

/**
 * 解决文件名冲突
 * 如果目标文件名已存在，添加序号
 *
 * @param {string} fileName - 目标文件名
 * @param {Set<string>} existingNames - 当前目录已存在的文件名集合
 * @returns {string} 最终文件名
 */
function resolveConflict(fileName, existingNames) {
  let finalName = fileName;
  let counter = 1;

  while (existingNames.has(finalName.toLowerCase())) {
    const ext = path.extname(fileName);
    const base = path.basename(fileName, ext);
    finalName = `${base}_${counter}${ext}`;
    counter++;
  }

  existingNames.add(finalName.toLowerCase());
  return finalName;
}

/**
 * 递归复制目录并重命名文件
 *
 * @param {string} srcDir - 源目录绝对路径
 * @param {string} destDir - 目标目录绝对路径
 * @param {string} relativePath - 相对路径（用于日志记录）
 * @param {Array} changes - 变更记录数组
 */
async function copyAndRename(srcDir, destDir, relativePath, changes) {
  // 确保目标目录存在
  await fs.mkdir(destDir, { recursive: true });

  // 读取源目录内容
  const entries = await fs.readdir(srcDir, { withFileTypes: true });

  // 用于追踪当前目录中已使用的文件名（用于冲突检测）
  const existingNames = new Set();

  for (const entry of entries) {
    const srcPath = path.join(srcDir, entry.name);
    const entryRelativePath = path.join(relativePath, entry.name);

    if (entry.isDirectory()) {
      // 递归处理子目录
      const destSubDir = path.join(destDir, entry.name);
      await copyAndRename(srcPath, destSubDir, entryRelativePath, changes);
    } else if (entry.isFile()) {
      // 处理文件
      const originalName = entry.name;
      let newName = parseNewFileName(originalName);
      const needsRename = newName !== originalName;

      // 解决冲突
      const finalName = resolveConflict(newName, existingNames);
      const conflictResolved = finalName !== newName;

      // 确定状态
      let status;
      if (!needsRename) {
        status = "skipped";
      } else if (conflictResolved) {
        status = "conflict_resolved";
      } else {
        status = "renamed";
      }

      // 复制文件
      const destPath = path.join(destDir, finalName);
      await fs.copyFile(srcPath, destPath);

      // 记录变更
      const record = {
        originalPath: relativePath || "./",
        originalName: originalName,
        newPath: relativePath || "./",
        newName: finalName,
        status: status,
      };
      changes.push(record);

      // 控制台输出
      const statusIcon =
        status === "skipped"
          ? "⏭️"
          : status === "conflict_resolved"
            ? "⚠️"
            : "✅";
      const statusText =
        status === "skipped"
          ? "跳过"
          : status === "conflict_resolved"
            ? "冲突已解决"
            : "已重命名";

      if (status !== "skipped") {
        console.log(
          `${statusIcon} [${statusText}] ${entryRelativePath} -> ${path.join(relativePath, finalName)}`,
        );
      } else {
        console.log(`${statusIcon} [${statusText}] ${entryRelativePath}`);
      }
    }
  }
}

/**
 * 生成 JSON 日志文件
 */
async function generateJsonLog(sourceDir, targetDir, changes, logPath) {
  const renamedCount = changes.filter(
    (c) => c.status === "renamed" || c.status === "conflict_resolved",
  ).length;
  const skippedCount = changes.filter((c) => c.status === "skipped").length;

  const logData = {
    sourceDir: sourceDir,
    targetDir: targetDir,
    createdAt: new Date().toISOString(),
    summary: {
      total: changes.length,
      renamed: renamedCount,
      skipped: skippedCount,
    },
    changes: changes,
  };

  await fs.writeFile(logPath, JSON.stringify(logData, null, 2), "utf-8");
  console.log(`\n[LOG] JSON 日志已生成: ${logPath}`);
}

/**
 * 生成 Excel 报告
 */
async function generateExcelReport(sourceDir, targetDir, changes, excelPath) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "批量重命名工具";
  workbook.created = new Date();

  const worksheet = workbook.addWorksheet("变更报告");

  // 设置列
  worksheet.columns = [
    { header: "序号", key: "index", width: 8 },
    { header: "原始路径", key: "originalPath", width: 30 },
    { header: "原始文件名", key: "originalName", width: 35 },
    { header: "新文件名", key: "newName", width: 35 },
    { header: "状态", key: "status", width: 15 },
  ];

  // 设置表头样式
  const headerRow = worksheet.getRow(1);
  headerRow.font = { bold: true, color: { argb: "FFFFFFFF" } };
  headerRow.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF4472C4" },
  };
  headerRow.alignment = { vertical: "middle", horizontal: "center" };
  headerRow.height = 25;

  // 添加数据行
  changes.forEach((record, index) => {
    const statusText =
      record.status === "skipped"
        ? "跳过"
        : record.status === "conflict_resolved"
          ? "冲突已解决"
          : "已重命名";

    const row = worksheet.addRow({
      index: index + 1,
      originalPath: record.originalPath,
      originalName: record.originalName,
      newName: record.newName,
      status: statusText,
    });

    // 根据状态设置行背景色
    if (record.status === "skipped") {
      row.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFF2F2F2" },
      };
    } else if (record.status === "conflict_resolved") {
      row.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFFFF2CC" },
      };
    } else {
      row.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFE2EFDA" },
      };
    }
  });

  // 添加边框
  worksheet.eachRow((row) => {
    row.eachCell((cell) => {
      cell.border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" },
      };
    });
  });

  // 冻结首行
  worksheet.views = [{ state: "frozen", ySplit: 1 }];

  // 保存文件
  await workbook.xlsx.writeFile(excelPath);
  console.log(`[EXCEL] Excel 报告已生成: ${excelPath}`);
}

// ============================================
// 主入口
// ============================================

async function main() {
  console.log("批量重命名工具启动...");

  // 解析命令行参数
  const args = process.argv.slice(2);

  if (args.length === 0) {
    console.error("[ERROR] 请提供源文件夹名称");
    console.error("用法: bun run src/index.js <文件夹名称>");
    process.exit(1);
  }

  const sourceDirName = args[0];
  const cwd = process.cwd();
  const sourceDirPath = path.join(cwd, sourceDirName);

  // 检查源文件夹是否存在
  try {
    const stats = await fs.stat(sourceDirPath);
    if (!stats.isDirectory()) {
      console.error(`[ERROR] "${sourceDirName}" 不是一个文件夹`);
      process.exit(1);
    }
  } catch (error) {
    console.error(`[ERROR] 文件夹 "${sourceDirName}" 不存在`);
    process.exit(1);
  }

  // 定义输出路径
  const targetDirName = `${sourceDirName}_renamed`;
  const targetDirPath = path.join(cwd, targetDirName);
  const logPath = path.join(cwd, `${targetDirName}.log`);
  const excelPath = path.join(cwd, `${sourceDirName}_变更报告.xlsx`);

  // 检查目标文件夹是否已存在
  try {
    await fs.access(targetDirPath);
    console.error(
      `[ERROR] 目标文件夹 "${targetDirName}" 已存在，请先删除或重命名`,
    );
    process.exit(1);
  } catch {
    // 不存在，可以继续
  }

  console.log("[START] 开始批量重命名...");
  console.log(`[INFO] 源文件夹: ${sourceDirName}`);
  console.log(`[INFO] 目标文件夹: ${targetDirName}`);
  console.log("----------------------------------------");

  // 执行复制和重命名
  const changes = [];
  await copyAndRename(sourceDirPath, targetDirPath, "", changes);

  console.log("----------------------------------------");

  // 统计信息
  const renamedCount = changes.filter(
    (c) => c.status === "renamed" || c.status === "conflict_resolved",
  ).length;
  const skippedCount = changes.filter((c) => c.status === "skipped").length;
  const conflictCount = changes.filter(
    (c) => c.status === "conflict_resolved",
  ).length;

  console.log(`\n[STATS] 统计信息:`);
  console.log(`   总文件数: ${changes.length}`);
  console.log(`   已重命名: ${renamedCount}`);
  console.log(`   已跳过: ${skippedCount}`);
  if (conflictCount > 0) {
    console.log(`   冲突解决: ${conflictCount}`);
  }

  // 生成日志和报告
  await generateJsonLog(sourceDirName, targetDirName, changes, logPath);
  await generateExcelReport(sourceDirName, targetDirName, changes, excelPath);

  console.log("\n[DONE] 完成!");
}

// 运行主函数
main().catch((error) => {
  console.error("[ERROR] 发生错误:", error.message);
  console.error(error.stack);
  process.exit(1);
});
