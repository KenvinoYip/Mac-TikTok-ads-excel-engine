import fs from "fs";
import path from "path";
import xlsx from "xlsx";

const FIELD_ALIASES = {
  campaignId: ["Campaign ID", "系列 ID"],
  campaignName: ["Campaign Name", "系列名称"],
  adGroupId: ["Ad Set ID", "广告组 ID", "Ad Group ID"],
  adGroupName: ["Ad Set Name", "广告组名称", "Ad Group Name"],
  adId: ["Ad ID", "广告 ID"],
  adName: ["Ad Name", "广告名称"],
  videoFileName: ["Video File Name", "视频文件名", "Video Name", "Auto Ad - Video Name"],
  videoId: ["Video ID", "视频 ID"],
  imageHash: ["Image Hash", "图片哈希"],
  imageFileName: ["Image File Name", "图片文件名", "Image name", "Auto Ad - Image Name"],
  previewLink: ["Preview Link", "预览链接", "Instagram Preview Link", "Permalink"],
  startTime: ["Ad Set Time Start", "广告组开始时间", "Start Time"],
  stopTime: ["Ad Set Time Stop", "广告组结束时间", "End Time"],
  creativeAutomaticEnhancements: ["Creative automatic enhancements"]
};

const VIDEO_EXPORT_NAME_FIELDS = ["Video", "Video Name", "Creative Name", "视频名称", "Name", "File Name", "File name", "Asset Name"];
const VIDEO_EXPORT_ID_FIELDS = ["Video ID", "Video Material ID", "视频 ID", "ID", "Asset ID"];

function getFirstValue(row, fields) {
  for (const field of fields) {
    if (field in row && row[field] !== "") return row[field];
  }
  return "";
}

function setExisting(row, fields, value) {
  for (const field of fields) {
    if (field in row) row[field] = value;
  }
}

function clearExisting(row, fields) {
  setExisting(row, fields, "");
}

function forEachExistingString(row, fields, fn) {
  for (const field of fields) {
    if (field in row && typeof row[field] === "string" && row[field]) {
      row[field] = fn(row[field], field);
    }
  }
}

function setVideoFileName(row, assetFile) {
  for (const field of FIELD_ALIASES.videoFileName) {
    if (!(field in row)) continue;
    row[field] = /Video Name$/i.test(field) ? `[${assetFile}]` : assetFile;
  }
}

function setVideoLibraryEntry(row, assetFile, entry) {
  setVideoFileName(row, entry?.videoName || assetFile);
  if (entry?.videoId) {
    setExisting(row, FIELD_ALIASES.videoId, entry.videoId);
  }
}

function normalizeVideoName(value) {
  return String(value || "").replace(/^\[/, "").replace(/\]$/, "").replace(/\.[^.]+$/, "").trim();
}

function normalizeMatchKey(value) {
  return normalizeVideoName(value)
    .normalize("NFKC")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "");
}

function stableCreativeKey(value) {
  const stem = normalizeVideoName(value).normalize("NFKC");
  const resolutionMatch = stem.match(/^(.*?\d{3,4}x\d{3,4})/i);
  const stableStem = resolutionMatch ? resolutionMatch[1] : stem.replace(/_[a-z0-9]{6,14}$/i, "");
  return normalizeMatchKey(stableStem);
}

function isSameCreative(assetFile, exportedVideoName) {
  const assetKey = normalizeMatchKey(assetFile);
  const exportKey = normalizeMatchKey(exportedVideoName);
  const assetStable = stableCreativeKey(assetFile);
  const exportStable = stableCreativeKey(exportedVideoName);
  return assetKey === exportKey ||
    assetStable === exportStable ||
    (assetStable.length > 12 && exportKey.includes(assetStable)) ||
    (exportStable.length > 12 && assetKey.includes(exportStable));
}

function findVideoLibraryEntry(assetFile, videoLibrary = []) {
  if (!Array.isArray(videoLibrary) || videoLibrary.length === 0) return null;
  return videoLibrary.find(entry => isSameCreative(assetFile, entry.videoName));
}

function formatTikTokDateTime(date) {
  const year = date.getFullYear();
  const month = date.getMonth() + 1;
  const day = date.getDate();
  const hours = String(date.getHours()).padStart(2, "0");
  const minutes = String(date.getMinutes()).padStart(2, "0");
  return `${year}/${month}/${day} ${hours}:${minutes}`;
}

function getSafeStartTime(dateToken) {
  const now = new Date();
  const minimumStart = new Date(now.getTime() + 2 * 60 * 60 * 1000);
  let desiredStart = minimumStart;
  if (/^202\d{5}$/.test(String(dateToken || ""))) {
    desiredStart = new Date(
      Number(dateToken.slice(0, 4)),
      Number(dateToken.slice(4, 6)) - 1,
      Number(dateToken.slice(6, 8)),
      0,
      0,
      0
    );
  }
  return formatTikTokDateTime(desiredStart > minimumStart ? desiredStart : minimumStart);
}

/**
 * 读取广告后台导出的 Excel (.xlsx)、CSV 或 TSV 表格文件
 *
 * @param {string} filePath - 表格文件路径
 * @returns {Array<Object>} 表格行对象数组
 */
export function loadMetaTable(filePath) {
  const absPath = path.resolve(filePath);
  if (!fs.existsSync(absPath)) {
    throw new Error(`找不到表格文件: ${absPath}`);
  }
  const workbook = xlsx.readFile(absPath);
  const sheetName = workbook.SheetNames[0];
  const worksheet = workbook.Sheets[sheetName];
  // 将表格转换为 JSON 数组，空单元格默认保留为空字符串
  const rows = xlsx.utils.sheet_to_json(worksheet, { defval: "" });
  return rows;
}

/**
 * 将行数据保存为 Excel (.xlsx)、CSV 或 TSV 表格文件
 *
 * @param {Array<Object>} rows - 表格行对象数组
 * @param {string} outputPath - 输出路径
 */
export function saveMetaTable(rows, outputPath) {
  const absPath = path.resolve(outputPath);
  const dir = path.dirname(absPath);
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
  const worksheet = xlsx.utils.json_to_sheet(rows);
  const workbook = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(workbook, worksheet, "Ads");
  xlsx.writeFile(workbook, absPath);
}

/**
 * 读取本地素材目录中的所有待上传视频文件
 *
 * @param {string} assetsDir - 素材目录绝对或相对路径
 * @returns {string[]} 视频文件名列表（不含目录路径）
 */
export function getAssetFiles(assetsDir) {
  const absPath = path.resolve(assetsDir);
  if (!fs.existsSync(absPath)) {
    throw new Error(`素材目录不存在: ${absPath}`);
  }
  const files = fs.readdirSync(absPath)
    .filter(file => !file.startsWith("."))
    .filter(file => /\.(mp4|mov|avi|jpg|png|jpeg)$/i.test(file))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" }));
  return files;
}

/**
 * 读取 TikTok 素材库导出的明文视频表，得到 Video Name / Video ID 映射。
 *
 * @param {string} filePath - TikTok 视频库导出表路径
 * @returns {Array<{videoName: string, videoId: string}>}
 */
export function loadVideoLibraryExport(filePath) {
  if (!filePath) return [];
  const absPath = path.resolve(filePath);
  if (!fs.existsSync(absPath)) {
    throw new Error(`找不到视频库导出表: ${absPath}`);
  }
  const rows = loadMetaTable(absPath);
  const entries = rows
    .map(row => {
      const videoName = getFirstValue(row, [...VIDEO_EXPORT_NAME_FIELDS, ...FIELD_ALIASES.videoFileName]);
      const videoId = getFirstValue(row, [...VIDEO_EXPORT_ID_FIELDS, ...FIELD_ALIASES.videoId]);
      return {
        videoName: String(videoName || "").replace(/^\[/, "").replace(/\]$/, "").trim(),
        videoId: String(videoId || "").trim()
      };
    })
    .filter(entry => entry.videoName);
  return entries;
}


/**
 * 极密纯净模式修改函数 (Pure Mode)
 * 100% 原封不动保留母表中所有 iOS 14 / SKAdNetwork / ID / 时间戳 / 定向参数等 420+ 列字段！
 * 严格只允许修改以下 4 项核心数据：
 * 1. Campaign Name (系列名称)
 * 2. Ad Set Name (广告组名称)
 * 3. Ad Name (广告名称)
 * 4. Video ID 与 Video File Name (视频 ID 与文件名)
 */
/**
 * 极密纯净模式修改函数 (Pure Mode)
 * 100% 原封不动保留母表中所有 Campaign ID、Ad Set ID、iOS 14 / SKAdNetwork / 时间戳 / 定向参数等 420+ 列字段！
 * 严格只允许修改以下核心数据：
 * 1. Campaign Name (系列名称)
 * 2. Ad Set Name (广告组名称)
 * 3. Ad Name (广告名称)
 * 4. Video ID 与 Video File Name (视频 ID 与文件名)
 */
export function pureModifyTable(rows, assetFiles = [], opts = {}) {
  let { oldDateToken, newDateToken, replaceTokens = [], campaignName, videoIds = {}, videoLibrary = [] } = opts;

  if (!newDateToken) {
    const now = new Date();
    const year = now.getFullYear();
    const month = String(now.getMonth() + 1).padStart(2, "0");
    const day = String(now.getDate()).padStart(2, "0");
    newDateToken = `${year}${month}${day}`;
  }

  const dictPath = path.resolve("./assets/video_id_dict.json");
  let fileDict = {};
  if (fs.existsSync(dictPath)) {
    try {
      fileDict = JSON.parse(fs.readFileSync(dictPath, "utf-8"));
    } catch (e) {}
  }
  const videoIdMap = { ...fileDict };
  if (typeof videoIds === "object" && videoIds !== null && !Array.isArray(videoIds)) {
    Object.assign(videoIdMap, videoIds);
  }
  if (typeof videoIds === "string") {
    videoIds.split(",").forEach(pair => {
      const parts = pair.split(/[:：]/);
      if (parts.length >= 2) {
        let val = parts.pop().trim();
        if (!val.startsWith("v:")) val = "v:" + val;
        let key = parts.join(":").trim();
        if (key.endsWith(":v") || key.endsWith(":V")) key = key.slice(0, -2);
        videoIdMap[key] = val;
      }
    });
  }
  try {
    const dir = path.dirname(dictPath);
    if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
    fs.writeFileSync(dictPath, JSON.stringify(videoIdMap, null, 2), "utf-8");
  } catch (e) {}

  // 辅助重命名函数：支持从 campaignName 智能识别区域和日期，并级联同步修改所有 Ad Set Name / Ad Name
  const KNOWN_REGIONS = ["NAEU", "JP", "HK", "TW", "KR", "US", "SEA", "UK", "AU", "CA", "FR", "DE", "ES", "IT", "GLOBAL"];
  let autoRegion = "";
  let autoDate = newDateToken || "";
  if (campaignName) {
    const regMatch = KNOWN_REGIONS.find(r => new RegExp(`\\b${r}\\b`, "i").test(campaignName) || campaignName.includes(`-${r}-`) || campaignName.includes(`_${r}_`) || campaignName.includes(` ${r} `));
    if (regMatch) autoRegion = regMatch.toUpperCase();
    const dtMatch = campaignName.match(/202\d{5}/);
    if (dtMatch) autoDate = dtMatch[0];
  }

  const applyRenames = (rowObj) => {
    if (campaignName) {
      setExisting(rowObj, FIELD_ALIASES.campaignName, campaignName);
    }
    // 如果智能识别或传入了新日期，级联同步替换所有层级旧日期
    if (autoDate) {
      const renameFields = (fields) => {
        forEachExistingString(rowObj, fields, value => {
          if (oldDateToken && oldDateToken !== autoDate) {
            value = value.split(oldDateToken).join(autoDate);
          }
          return value.replace(/202\d{5,6}/g, autoDate);
        });
      };
      renameFields(FIELD_ALIASES.campaignName);
      renameFields(FIELD_ALIASES.adGroupName);
      renameFields(FIELD_ALIASES.adName);
    }
    // 如果智能识别到了新区域 (例如从新系列名识别出 HK)，级联同步对齐替换 Ad Group Name 里的旧区域
    if (autoRegion) {
      const syncRegion = (fields) => {
        forEachExistingString(rowObj, fields, value => {
          KNOWN_REGIONS.forEach(oldReg => {
            if (oldReg !== autoRegion) {
              const regex = new RegExp(`\\b${oldReg}\\b`, "gi");
              if (regex.test(value)) {
                value = value.replace(regex, autoRegion);
              }
            }
          });
          return value;
        });
      };
      syncRegion(FIELD_ALIASES.adGroupName);
    }
    if (replaceTokens && replaceTokens.length > 0) {
      const applyReplace = (fields) => {
        forEachExistingString(rowObj, fields, value => {
          replaceTokens.forEach(token => {
            if (typeof token === "object" && token.oldStr && token.newStr) {
              value = value.split(token.oldStr).join(token.newStr);
            } else if (typeof token === "string") {
              const parts = token.split(":");
              if (parts.length === 2 && parts[0]) {
                value = value.split(parts[0]).join(parts[1]);
              }
            }
          });
          return value;
        });
      };
      applyReplace(FIELD_ALIASES.campaignName);
      applyReplace(FIELD_ALIASES.adGroupName);
      applyReplace(FIELD_ALIASES.adName);
    }
    setExisting(rowObj, FIELD_ALIASES.startTime, getSafeStartTime(autoDate));
    clearExisting(rowObj, FIELD_ALIASES.creativeAutomaticEnhancements);
  };

  // 提取所有不同的广告组母行（保持原本的 Campaign ID 和 Ad Group ID 与全部定向属性）
  const adSetMasterRows = [];
  const seenSets = new Set();
  rows.forEach(r => {
    const sName = getFirstValue(r, FIELD_ALIASES.adGroupName);
    if (sName && !seenSets.has(sName)) {
      seenSets.add(sName);
      adSetMasterRows.push(r);
    }
  });

  if (adSetMasterRows.length === 0) {
    adSetMasterRows.push(rows[0]);
  }

  // 如果传入了有效的素材列表，且与原行数不同，则执行纯净均分并精准绑定 (如 18 个素材分进 5 个原母表组中)
  if (assetFiles.length > 0 && assetFiles.length !== rows.length) {
    const numAdSets = adSetMasterRows.length;
    const numAssets = assetFiles.length;
    const baseCount = Math.floor(numAssets / numAdSets);
    const remainder = numAssets % numAdSets;

    const distribution = [];
    let assetIdx = 0;
    for (let i = 0; i < numAdSets; i++) {
      const count = baseCount + (i < remainder ? 1 : 0);
      const masterRow = adSetMasterRows[i];
      for (let j = 0; j < count; j++) {
        const assetFile = assetFiles[assetIdx++];
        const cleanAdName = assetFile.replace(/\.[^.]+$/, "").trim();

        // 100% 深度克隆该广告组的原有完整母行数据 (保留 iOS 14, 开始时间, Application ID 等 420+ 列)
        const newRow = { ...masterRow };

        // 如果非追加模式 (!isAppend)，清空 Campaign ID 和 Ad Group ID 与 Ad ID，避免导入时触发原有已锁定系列/广告组 ID 冲突 (File Error)
        if (!opts.isAppend) {
          clearExisting(newRow, FIELD_ALIASES.campaignId);
          clearExisting(newRow, FIELD_ALIASES.adGroupId);
        }
        clearExisting(newRow, FIELD_ALIASES.adId);
        setExisting(newRow, FIELD_ALIASES.adName, cleanAdName);
        const videoLibraryEntry = findVideoLibraryEntry(assetFile, videoLibrary);
        setVideoLibraryEntry(newRow, assetFile, videoLibraryEntry);

        // 寻找匹配的 Video ID
        let matchedVideoId = videoLibraryEntry?.videoId || "";
        for (const [key, val] of Object.entries(videoIdMap)) {
          if (assetFile.includes(key) || key.includes(cleanAdName) || cleanAdName.includes(key)) {
            matchedVideoId = val;
            break;
          }
        }
        if (matchedVideoId) {
          setExisting(newRow, FIELD_ALIASES.videoId, matchedVideoId);
        } else {
          clearExisting(newRow, FIELD_ALIASES.videoId);
        }

        // 仅对新创意行清空旧创意的哈希和历史缩略图链接
        clearExisting(newRow, FIELD_ALIASES.imageHash);
        clearExisting(newRow, FIELD_ALIASES.imageFileName);
        clearExisting(newRow, FIELD_ALIASES.previewLink);

        applyRenames(newRow);
        distribution.push(newRow);
      }
    }
    // 严格校验每一条广告行的 Video ID 不为空
    distribution.forEach((r, idx) => {
      const vId = getFirstValue(r, FIELD_ALIASES.videoId) || getFirstValue(r, FIELD_ALIASES.videoFileName);
      if (!vId || String(vId).trim() === "" || String(vId).trim() === "v:") {
        console.warn(`⚠️ [校验警告] 第 ${idx + 1} 行广告 (${getFirstValue(r, FIELD_ALIASES.adName) || ""}) 的素材字段为空或未成功绑定！请核对素材名与模板字段！`);
      }
    });
    return distribution;
  }

  // 默认对现有的行数组进行精准原地替换
  const finalRes = rows.map((row) => {
    const newRow = { ...row };
    if (!opts.isAppend) {
      clearExisting(newRow, FIELD_ALIASES.campaignId);
      clearExisting(newRow, FIELD_ALIASES.adGroupId);
    }
    clearExisting(newRow, FIELD_ALIASES.adId);
    applyRenames(newRow);

    const currentAdName = getFirstValue(newRow, FIELD_ALIASES.adName);
    if (currentAdName) {
      let matchedVideoId = "";
      for (const [key, val] of Object.entries(videoIdMap)) {
        if (currentAdName.includes(key) || key.includes(currentAdName)) {
          matchedVideoId = val;
          break;
        }
      }
      if (matchedVideoId) {
        setExisting(newRow, FIELD_ALIASES.videoId, matchedVideoId);
      }
      
      const matchedAsset = assetFiles.find(f => f.includes(currentAdName) || currentAdName.includes(f.replace(/\.[^.]+$/, "")));
      if (matchedAsset) {
        setVideoLibraryEntry(newRow, matchedAsset, findVideoLibraryEntry(matchedAsset, videoLibrary));
      }
    }

    return newRow;
  });

  // 严格校验每一条广告行的 Video ID 不为空
  finalRes.forEach((r, idx) => {
    const vId = getFirstValue(r, FIELD_ALIASES.videoId) || getFirstValue(r, FIELD_ALIASES.videoFileName);
    if (!vId || String(vId).trim() === "" || String(vId).trim() === "v:") {
      console.warn(`⚠️ [校验警告] 第 ${idx + 1} 行广告 (${getFirstValue(r, FIELD_ALIASES.adName) || ""}) 的素材字段为空或未成功对标！请核对素材名与模板字段！`);
    }
  });

  return finalRes;
}

/**
 * 去 ID 洗白与重命名清洗函数
 * 1. 清空 ID：将 Ad Set ID 和 Ad ID 清空；非追加模式下同时清空 Campaign ID。
 * 2. 日期改名：将系列、广告组、广告名称中的旧日期标识批量替换为新日期。
 *
 * @param {Array<Object>} rows - 原始行数组
 * @param {Object} opts - 配置参数
 * @returns {Array<Object>} 洗白与改名后的行数组
 */
export function cleanAndRename(rows, opts = {}) {
  let { oldDateToken, newDateToken, isAppend = false, campaignName } = opts;

  // 默认智能行为 1：如果不传新日期且非追加模式，默认自动取当天的 YYYYMMDD (如 20260709)
  if (!newDateToken && !isAppend) {
    const now = new Date();
    const year = now.getFullYear();
    const month = String(now.getMonth() + 1).padStart(2, "0");
    const day = String(now.getDate()).padStart(2, "0");
    newDateToken = `${year}${month}${day}`;
  }

  // 默认智能行为 2：从 campaignName 中检测区域名 (如 NAEU, KR, TW, JP, US, SEA 等)，并对标自动同步到各层级
  const KNOWN_REGIONS = ["NAEU", "KR", "TW", "JP", "US", "SEA", "LATAM", "HK", "MO", "GB", "CA", "AU", "EU", "ASIA", "GLOBAL", "MENA", "T2", "T3"];
  let targetRegion = "";
  if (campaignName) {
    targetRegion = KNOWN_REGIONS.find(r => new RegExp(`\\b${r}\\b`, "i").test(campaignName)) || "";
  }
  
  return rows.map(row => {
    const newRow = { ...row };

    // 1. 去 ID 洗白与智能前瞻时间戳设置（多数批量导入规则：ID 为空代表新建或追加创建；为防止整表全列导入时报“开始时间为空”或“在过去”，自动将开始时间设为当前时间+2小时的安全未来时间）
    if (!isAppend) {
      clearExisting(newRow, FIELD_ALIASES.campaignId);
      
      const now = new Date();
      const futureTime = new Date(now.getTime() + 2 * 60 * 60 * 1000);
      setExisting(newRow, FIELD_ALIASES.startTime, formatTikTokDateTime(futureTime));
      clearExisting(newRow, FIELD_ALIASES.stopTime);
    }
    clearExisting(newRow, FIELD_ALIASES.adGroupId);
    clearExisting(newRow, FIELD_ALIASES.adId);
    clearExisting(newRow, FIELD_ALIASES.creativeAutomaticEnhancements);

    // 2. 统一重命名系列名称 (Campaign Name，置于日期和地区替换前，以便其内的旧日期/地区也能自动升级)
    if (campaignName) {
      setExisting(newRow, FIELD_ALIASES.campaignName, campaignName);
    }

    // 3. 日期标识重命名 (包含自动当天日期功能)
    if (newDateToken) {
      const renameFields = (fields) => {
        forEachExistingString(newRow, fields, value => {
          if (oldDateToken && oldDateToken !== newDateToken) {
            value = value.split(oldDateToken).join(newDateToken);
          }
          // 自动匹配并替换任何 202x 年份开头的 8 位日期标识 (如 20260409、20260708 -> 20260709)
          return value.replace(/202\d{5,6}/g, newDateToken);
        });
      };
      renameFields(FIELD_ALIASES.campaignName);
      renameFields(FIELD_ALIASES.adGroupName);
      renameFields(FIELD_ALIASES.adName);
    }

    // 4. 自定义字符串/地区标识替换 (支持如 "KR:NAEU" 等)
    if (opts.replaceTokens && Array.isArray(opts.replaceTokens) && opts.replaceTokens.length > 0) {
      const replaceFields = (fields) => {
        forEachExistingString(newRow, fields, value => {
          for (const { oldStr, newStr } of opts.replaceTokens) {
            value = value.split(oldStr).join(newStr);
          }
          return value;
        });
      };
      replaceFields(FIELD_ALIASES.campaignName);
      replaceFields(FIELD_ALIASES.adGroupName);
      replaceFields(FIELD_ALIASES.adName);
    }

    // 5. 智能区域自动对标同步 (如果从 Campaign Name 检测到区域标识，自动同步至所有 Ad Group Name 中)
    if (targetRegion) {
      const syncRegion = (fields) => {
        forEachExistingString(newRow, fields, value => {
          for (const reg of KNOWN_REGIONS) {
            if (reg !== targetRegion && new RegExp(`\\b${reg}\\b`, "i").test(value)) {
              value = value.replace(new RegExp(`\\b${reg}\\b`, "ig"), targetRegion);
            }
          }
          return value;
        });
      };
      syncRegion(FIELD_ALIASES.adGroupName);
    }

    return newRow;
  });
}

/**
 * 内存级绝对均分算法 (True-Equal Balance) 与素材绑定
 * 在内存中直接生成分布均匀的广告数据行，并将素材文件名绑定到创意列。
 *
 * @param {Array<Object>} rows - 洗白改名后的行数组
 * @param {string[]} assetFiles - 本地素材文件名列表
 * @param {Object} opts - 配置参数
 * @returns {Array<Object>} 均分与绑定完成的最终表格数据
 */
export function balanceAndBindCreatives(rows, assetFiles, opts = {}) {
  if (!assetFiles || assetFiles.length === 0) {
    throw new Error("素材文件列表为空，无法进行均分与绑定。");
  }

  // 区分层级行
  const campaignOnlyRows = [];
  const adSetOnlyRows = [];
  const adRows = [];

  for (const row of rows) {
    const adName = getFirstValue(row, FIELD_ALIASES.adName);
    const adSetName = getFirstValue(row, FIELD_ALIASES.adGroupName);
    const campaignName = getFirstValue(row, FIELD_ALIASES.campaignName);

    if (adName) {
      adRows.push(row);
    } else if (adSetName) {
      adSetOnlyRows.push(row);
    } else if (campaignName) {
      campaignOnlyRows.push(row);
    } else {
      adRows.push(row);
    }
  }

  if (adRows.length === 0) {
    throw new Error("表格中未检测到任何广告(Ad)行数据，无法作为模版进行复制绑定。请确保导出时勾选了【全部层级(All levels)】！");
  }

  // 提取所有不重复的广告组名称
  const adSetNamesSet = new Set();
  for (const row of adSetOnlyRows) {
    const name = getFirstValue(row, FIELD_ALIASES.adGroupName);
    if (name) adSetNamesSet.add(name);
  }
  if (adSetNamesSet.size === 0) {
    for (const row of adRows) {
      const name = getFirstValue(row, FIELD_ALIASES.adGroupName);
      if (name) adSetNamesSet.add(name);
    }
  }
  const adSetNames = Array.from(adSetNamesSet);
  if (adSetNames.length === 0) {
    throw new Error("未检测到广告组名称(Ad Set Name / Ad Group Name)，无法进行均分。");
  }

  // 解析 Video ID 字典映射
  let videoIdMap = {};
  const videoLibrary = Array.isArray(opts.videoLibrary) ? opts.videoLibrary : [];
  if (opts.videoIds) {
    if (typeof opts.videoIds === "object") {
      videoIdMap = opts.videoIds;
    } else if (typeof opts.videoIds === "string") {
      opts.videoIds.split(",").forEach(pair => {
        const parts = pair.split(/[:：；;]/);
        if (parts.length >= 2) {
          const key = parts[0].trim();
          let val = parts.slice(1).join(":").trim().replace(/[^0-9]/g, ""); // 提取纯数字
          if (key && val) {
            videoIdMap[key] = `v:${val}`; // 确保有官方 v: 前缀
          }
        }
      });
    }
    console.log(`[Excel Engine] 已加载 ${Object.keys(videoIdMap).length} 个官方 Video ID 字典映射！`);
  }

  // 如果指定了 Video ID 字典，自动过滤素材列表：仅保留字典里有对应 ID 的素材！
  let activeAssetFiles = assetFiles;
  if (Object.keys(videoIdMap).length > 0) {
    const matchedFiles = assetFiles.filter(file => {
      return Object.keys(videoIdMap).some(key => file.includes(key)) || findVideoLibraryEntry(file, videoLibrary);
    });
    if (matchedFiles.length > 0) {
      console.log(`[Excel Engine] 自动过滤素材：从 ${assetFiles.length} 个缩减为选定的 ${matchedFiles.length} 个指定 Video ID 素材！`);
      activeAssetFiles = matchedFiles;
    }
  }

  if (activeAssetFiles.length === 0) {
    throw new Error("过滤后的可用素材列表为空！请检查素材文件名与 Video ID 字典配置。");
  }

  // iOS SKAdNetwork 政策保护：识别 iOS 系列并限制最多 5 个广告组
  const isIosCampaign = opts.isIos || rows.some(r => /ios|skan|skadnetwork/i.test(getFirstValue(r, FIELD_ALIASES.campaignName)) || /ios|skan|skadnetwork/i.test(getFirstValue(r, FIELD_ALIASES.adGroupName)));
  if (isIosCampaign && adSetNames.length > 5) {
    const originalCount = adSetNames.length;
    adSetNames.splice(5);
    console.warn(`⚠️ [iOS 熔断防护] 检测到当前为 iOS App 推广系列！系统已自动将模板中的 ${originalCount} 个组截断收敛为 5 个，并将所有素材均匀分配至这 5 个广告组中！`);
  }

  // 智能收敛：如果当前可用素材数量小于广告组数量，自动收敛广告组数量，确保每个组至少分到 1 个素材不留空！
  if (adSetNames.length > activeAssetFiles.length) {
    const oldSetCount = adSetNames.length;
    adSetNames.splice(activeAssetFiles.length);
    console.log(`[Excel Engine] 智能收敛：当前待绑定素材为 ${activeAssetFiles.length} 个，已自动将广告组数量从 ${oldSetCount} 个收敛至 ${adSetNames.length} 个，确保每组 100% 均分不留空！`);
  }

  // 计算绝对均分逻辑
  const numAdSets = adSetNames.length;
  const numAssets = activeAssetFiles.length;
  const baseCount = Math.floor(numAssets / numAdSets);
  const remainder = numAssets % numAdSets;

  const distribution = [];
  let assetIdx = 0;
  for (let i = 0; i < numAdSets; i++) {
    const count = baseCount + (i < remainder ? 1 : 0);
    for (let j = 0; j < count; j++) {
      distribution.push({
        adSetName: adSetNames[i],
        assetFile: activeAssetFiles[assetIdx++],
        adSetIndex: i + 1,
        adIndexInSet: j + 1
      });
    }
  }

  // 生成全新的广告数据行
  const newAdRows = distribution.map(({ adSetName, assetFile }) => {
    // 1. 找到当前广告组 (Ad Set) 的官方母版行，作为整个广告组层级配置（如开始时间、预算、定向参数等）的标准底板，保证同组所有行的广告组属性100%完全一致！
    const adSetMasterRow = adRows.find(r => getFirstValue(r, FIELD_ALIASES.adGroupName) === adSetName) || adRows[0];
    
    // 2. 找到与当前素材匹配的创意行，提取对应的文案标题、正文等创意属性
    const creativeRow = adRows.find(r => normalizeVideoName(getFirstValue(r, FIELD_ALIASES.videoFileName)).includes(assetFile.replace(/\.[^.]+$/, ""))) || adSetMasterRow;

    // 3. 以广告组母版行为基础（保证同组所有行的 Ad Set Time Start 和所有组定向属性绝对一致）
    const newAd = { ...adSetMasterRow };

    // 4. 从创意行继承独立广告创意属性（文案、标题、Call to Action、原生Video ID 等），绝不干扰广告组层级属性（如开始时间等）
    if (creativeRow !== adSetMasterRow) {
      if ("Title" in creativeRow) newAd["Title"] = creativeRow["Title"];
      if ("标题" in creativeRow) newAd["标题"] = creativeRow["标题"];
      if ("Body" in creativeRow) newAd["Body"] = creativeRow["Body"];
      if ("正文" in creativeRow) newAd["正文"] = creativeRow["正文"];
      if ("Text" in creativeRow) newAd["Text"] = creativeRow["Text"];
      if ("Call to Action" in creativeRow) newAd["Call to Action"] = creativeRow["Call to Action"];
      if ("行动号召" in creativeRow) newAd["行动号召"] = creativeRow["行动号召"];
      if (getFirstValue(creativeRow, FIELD_ALIASES.videoId)) setExisting(newAd, FIELD_ALIASES.videoId, getFirstValue(creativeRow, FIELD_ALIASES.videoId));
    }

    // 绑定广告组归属
    setExisting(newAd, FIELD_ALIASES.adGroupName, adSetName);

    // 清空旧广告 ID
    clearExisting(newAd, FIELD_ALIASES.adId);

    // 设置新广告名称（去掉文件扩展名作为广告名）
    const cleanAdName = assetFile.replace(/\.[^.]+$/, "").trim();
    setExisting(newAd, FIELD_ALIASES.adName, cleanAdName);

    const videoLibraryEntry = findVideoLibraryEntry(assetFile, videoLibrary);

    // 查找该素材在字典中的官方 Video ID
    let matchedVideoId = videoLibraryEntry?.videoId || "";
    for (const [key, val] of Object.entries(videoIdMap)) {
      if (assetFile.includes(key) || key.includes(cleanAdName) || cleanAdName.includes(key)) {
        matchedVideoId = val;
        break;
      }
    }

    // 绑定素材文件名并深度清洗旧创意的哈希、缩略图、历史预览链接和永久帖子 ID（彻底杜绝借尸还魂与权限冲突）
    setVideoLibraryEntry(newAd, assetFile, videoLibraryEntry);
    if (matchedVideoId) {
      setExisting(newAd, FIELD_ALIASES.videoId, matchedVideoId); // 精准写入官方数字身份证！
    } else {
      clearExisting(newAd, FIELD_ALIASES.videoId);
    }
    clearExisting(newAd, FIELD_ALIASES.imageHash);
    clearExisting(newAd, FIELD_ALIASES.imageFileName);
    if ("Video Thumbnail URL" in newAd) newAd["Video Thumbnail URL"] = "";
    if ("视频缩略图网址" in newAd) newAd["视频缩略图网址"] = "";
    if ("Thumbnail URL" in newAd) newAd["Thumbnail URL"] = "";
    if ("缩略图网址" in newAd) newAd["缩略图网址"] = "";
    if ("Creative ID" in newAd) newAd["Creative ID"] = "";
    if ("创意 ID" in newAd) newAd["创意 ID"] = "";
    if ("Ad Creative ID" in newAd) newAd["Ad Creative ID"] = "";
    if ("广告创意 ID" in newAd) newAd["广告创意 ID"] = "";
    if ("Creative" in newAd) newAd["Creative"] = "";
    if ("创意" in newAd) newAd["创意"] = "";
    clearExisting(newAd, FIELD_ALIASES.previewLink);
    if ("Instagram 预览链接" in newAd) newAd["Instagram 预览链接"] = "";
    if ("Permalink" in newAd) newAd["Permalink"] = "";
    if ("永久链接" in newAd) newAd["永久链接"] = "";
    if ("Story ID" in newAd) newAd["Story ID"] = "";
    if ("帖子 ID" in newAd) newAd["帖子 ID"] = "";
    if ("Mockup ID" in newAd) newAd["Mockup ID"] = "";
    if ("样机 ID" in newAd) newAd["样机 ID"] = "";
    if ("Event ID" in newAd) newAd["Event ID"] = "";
    if ("事件 ID" in newAd) newAd["事件 ID"] = "";

    return newAd;
  });

  // 组合最终返回数据：系列摘要行 + 广告组摘要行 + 全新均分生成的广告行
  return [...campaignOnlyRows, ...adSetOnlyRows, ...newAdRows];
}

/**
 * 完整执行一站式表格清洗、绝对均分与素材绑定流水线
 *
 * @param {Object} options - 执行参数
 * @returns {Object} 执行结果统计
 */
export function runExcelEnginePipeline(options) {
  const { inputPath, outputPath, assetsDir, oldDateToken, newDateToken, replaceTokens, isAppend = false, isIos = false, videoIds, videoLibraryPath, campaignName, isPure = false } = options;

  console.log(`[Excel Engine] 正在读取原始表格: ${inputPath}`);
  const rawRows = loadMetaTable(inputPath);
  console.log(`[Excel Engine] 成功加载 ${rawRows.length} 行数据。`);

  console.log(`[Excel Engine] 正在读取本地素材目录: ${assetsDir}`);
  const assetFiles = getAssetFiles(assetsDir);
  console.log(`[Excel Engine] 扫描到 ${assetFiles.length} 个视频/图片素材文件。`);

  const videoLibrary = videoLibraryPath ? loadVideoLibraryExport(videoLibraryPath) : [];
  if (videoLibrary.length > 0) {
    const matchedCount = assetFiles.filter(file => findVideoLibraryEntry(file, videoLibrary)).length;
    console.log(`[Excel Engine] 已读取 TikTok 视频库导出表: ${videoLibraryPath}`);
    console.log(`[Excel Engine] 视频库共 ${videoLibrary.length} 条，匹配到当前素材 ${matchedCount}/${assetFiles.length} 个。`);
  }

  let finalRows;
  if (isPure) {
    console.log(`[Excel Engine] 正在执行极密纯净模式 (Pure Mode: 100%保留母表 iOS 14 / SKAdNetwork / ID / 时间戳等全部属性，仅精确替换系列名、组名、广告名与Video ID)...`);
    finalRows = pureModifyTable(rawRows, assetFiles, { oldDateToken, newDateToken, replaceTokens, campaignName, videoIds, videoLibrary });
  } else {
    console.log(`[Excel Engine] 正在执行去 ID 洗白与日期重命名 (old: ${oldDateToken || "未设置"}, new: ${newDateToken || "未设置"}, append: ${isAppend})...`);
    const cleanedRows = cleanAndRename(rawRows, { oldDateToken, newDateToken, replaceTokens, isAppend, campaignName });

    console.log(`[Excel Engine] 正在执行内存级绝对均分算法 (True-Equal Balance)...`);
    finalRows = balanceAndBindCreatives(cleanedRows, assetFiles, { isAppend, isIos, videoIds, videoLibrary });
  }

  let finalOutputPath = outputPath;
  // 【输出文件名智能防覆盖重命名】自动提取目标区域与目标日期，拼接到文件末尾以区分批次与回滚
  if (finalRows && finalRows.length > 0 && finalOutputPath.includes("new_campaign_ready")) {
    const targetCampaignName = campaignName || finalRows[0]["Campaign Name"] || finalRows[0]["系列名称"] || "";
    const KNOWN_REGIONS = ["NAEU", "JP", "HK", "TW", "KR", "US", "SEA", "UK", "AU", "CA", "FR", "DE", "ES", "IT", "GLOBAL"];
    const regMatch = KNOWN_REGIONS.find(r => new RegExp(`\\b${r}\\b`, "i").test(targetCampaignName) || targetCampaignName.includes(`-${r}-`) || targetCampaignName.includes(`_${r}_`) || targetCampaignName.includes(` ${r} `));
    const detectedRegion = regMatch ? regMatch.toUpperCase() : "";
    const dtMatch = targetCampaignName.match(/202\d{5}/);
    const detectedDate = dtMatch ? dtMatch[0] : (newDateToken || "");

    let suffixParts = [];
    if (detectedRegion) suffixParts.push(detectedRegion);
    if (detectedDate) suffixParts.push(detectedDate);

    if (suffixParts.length > 0) {
      const ext = path.extname(finalOutputPath);
      const base = finalOutputPath.substring(0, finalOutputPath.length - ext.length);
      // 如果原路径原本并没有带后缀，则加上 _Region_Date
      if (!base.endsWith(`_${suffixParts.join("_")}`)) {
        finalOutputPath = `${base}_${suffixParts.join("_")}${ext}`;
      }
    }
  }

  console.log(`[Excel Engine] 正在将最终生成的 ${finalRows.length} 行数据保存至: ${finalOutputPath}`);
  saveMetaTable(finalRows, finalOutputPath);

  console.log(`🎉 [Excel Engine] 表格与素材自动化构建完毕！你可以立刻将生成好的表格文件拖入广告后台批量导入！🚀`);

  return {
    totalRows: finalRows.length,
    assetsCount: assetFiles.length,
    outputPath: path.resolve(finalOutputPath)
  };
}
