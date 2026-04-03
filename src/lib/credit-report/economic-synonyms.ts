/**
 * 经济术语同义词库
 * 用于智能识别相同含义的不同表述
 */

export interface SynonymGroup {
  canonical: string // 标准名称
  synonyms: string[] // 同义词列表
}

/**
 * 经济术语同义词组
 * 每组中的所有词语代表相同的含义
 */
export const ECONOMIC_SYNONYMS: SynonymGroup[] = [
  // 资产相关
  {
    canonical: '资产总额',
    synonyms: ['总资产', '资产合计', '全部资产', '资产总和', '资产总计', '资产', '总资产额']
  },
  {
    canonical: '流动资产',
    synonyms: ['流动资产合计', '流动资产总额', '流动资产总计']
  },
  {
    canonical: '固定资产',
    synonyms: ['固定资产原值', '固定资产总额', '固定资产合计', '固定资产总计']
  },
  {
    canonical: '无形资产',
    synonyms: ['无形资产总额', '无形资产合计', '无形资产总计']
  },
  {
    canonical: '负债总额',
    synonyms: ['总负债', '负债合计', '全部负债', '负债总和', '负债总计', '负债', '总负债额']
  },
  {
    canonical: '流动负债',
    synonyms: ['流动负债合计', '流动负债总额', '流动负债总计']
  },
  {
    canonical: '所有者权益',
    synonyms: ['股东权益', '净资产', '所有者权益合计', '股东权益合计', '权益', '总权益']
  },
  
  // 收入相关
  {
    canonical: '营业收入',
    synonyms: ['主营业务收入', '销售收入', '总收入', '营业总收入', '收益']
  },
  {
    canonical: '净利润',
    synonyms: ['净收益', '纯利润', '净收益额', '利润总额', '利润']
  },
  {
    canonical: '利润总额',
    synonyms: ['总利润', '利润合计', '总收益']
  },
  {
    canonical: '毛利润',
    synonyms: ['毛利', '毛收益']
  },
  {
    canonical: '营业利润',
    synonyms: ['经营利润', '经营收益']
  },
  
  // 成本费用相关
  {
    canonical: '营业成本',
    synonyms: ['主营业务成本', '销售成本', '成本总额', '总成本']
  },
  {
    canonical: '营业费用',
    synonyms: ['销售费用', '运营费用', '经营费用']
  },
  {
    canonical: '管理费用',
    synonyms: ['管理费用总额', '管理费用合计']
  },
  {
    canonical: '财务费用',
    synonyms: ['财务费用总额', '财务费用合计', '利息费用']
  },
  
  // 比率指标
  {
    canonical: '资产负债率',
    synonyms: ['负债比率', '债务比率', '杠杆比率']
  },
  {
    canonical: '净资产收益率',
    synonyms: ['ROE', '股东权益收益率']
  },
  {
    canonical: '总资产收益率',
    synonyms: ['ROA', '资产回报率']
  },
  {
    canonical: '毛利率',
    synonyms: ['销售毛利率', '毛利润率']
  },
  {
    canonical: '净利率',
    synonyms: ['净利润率', '净收益率', '销售净利率']
  },
  {
    canonical: '流动比率',
    synonyms: ['流动性比率']
  },
  {
    canonical: '速动比率',
    synonyms: ['酸性测试比率']
  },
  
  // 资本充足率相关（注意：这三个是不同的指标，不是同义词）
  {
    canonical: '资本充足率',
    synonyms: ['资本充足率指标', '资本充足率(%)', '资本充足率％', '资本充足率(2013)']
  },
  {
    canonical: '一级资本充足率',
    synonyms: ['一级资本充足率指标', '一级资本充足率(%)', '一级资本充足率％', '一级资本充足率(2013)']
  },
  {
    canonical: '核心一级资本充足率',
    synonyms: ['核心一级资本充足率指标', '核心一级资本充足率(%)', '核心一级资本充足率％', '核心一级资本充足率(2013)']
  },
  
  // 现金流相关
  {
    canonical: '经营活动现金流',
    synonyms: ['经营现金流量', '经营现金流净额']
  },
  {
    canonical: '投资活动现金流',
    synonyms: ['投资现金流量', '投资现金流净额']
  },
  {
    canonical: '筹资活动现金流',
    synonyms: ['筹资现金流量', '筹资现金流净额']
  },
  {
    canonical: '现金净增加额',
    synonyms: ['现金净流量', '现金流净额']
  },
  
  // 股本相关
  {
    canonical: '股本',
    synonyms: ['注册资本', '实收资本', '总股本']
  },
  {
    canonical: '每股收益',
    synonyms: ['EPS', '基本每股收益', '摊薄每股收益']
  },
  {
    canonical: '每股净资产',
    synonyms: ['每股账面价值', '每股账面净值']
  },
  
  // 其他常用指标
  {
    canonical: '存货',
    synonyms: ['库存', '存货余额', '库存商品']
  },
  {
    canonical: '应收账款',
    synonyms: ['应收账款净额', '应收款项']
  },
  {
    canonical: '应付账款',
    synonyms: ['应付账款净额', '应付款项']
  },
  {
    canonical: '货币资金',
    synonyms: ['现金', '现金及现金等价物', '货币资金余额']
  },
  {
    canonical: '销售收入',
    synonyms: ['销售额', '营业额', '营收']
  },
  {
    canonical: '销售成本',
    synonyms: ['销货成本', '营业成本']
  },
  
  // 工商信息相关
  {
    canonical: '法定代表人',
    synonyms: ['法人', '法人代表', '公司法人', '企业负责人', '董事长', '总经理']
  },
  {
    canonical: '注册地址',
    synonyms: ['公司地址', '企业地址', '办公地址', '住所', '经营地址', '公司住所']
  },
  // 注意：注册资本已在"股本"组中定义，不要重复定义
  
  {
    canonical: '增长率',
    synonyms: ['增长比例', '同比增幅', '增长率']
  },
  {
    canonical: '同比增长率',
    synonyms: ['同比增幅', '同比增减', '同期增长率']
  },
  {
    canonical: '环比增长率',
    synonyms: ['环比增幅', '环比增减']
  },
  {
    canonical: '市场份额',
    synonyms: ['市场占有率', '市场占比']
  },
  {
    canonical: '员工人数',
    synonyms: ['员工总数', '在职员工', '人员规模']
  },
  {
    canonical: '客户数量',
    synonyms: ['客户总数', '客户数', '客户规模']
  }
]

/**
 * 构建同义词到标准名称的映射
 */
export const synonymMap = new Map<string, string>()

ECONOMIC_SYNONYMS.forEach(group => {
  // 标准名称映射到自身
  synonymMap.set(group.canonical, group.canonical)
  // 同义词映射到标准名称
  group.synonyms.forEach(synonym => {
    synonymMap.set(synonym, group.canonical)
  })
})

/**
 * 获取字段的标准名称
 * @param fieldName 字段名称
 * @returns 标准名称，如果没有找到同义词则返回原名称
 */
export function getCanonicalFieldName(fieldName: string): string {
  if (!fieldName) return fieldName
  
  // 先提取核心字段名（取第一行）
  let coreFieldName = fieldName.trim()
  
  console.log(`    getCanonicalFieldName 输入长度: ${coreFieldName.length}`)
  console.log(`    getCanonicalFieldName 输入字符编码: ${Array.from(coreFieldName).map(c => c.charCodeAt(0)).join(' ')}`)
  console.log(`    getCanonicalFieldName 输入: "${coreFieldName}"`)
  
  // 处理各种换行符：\n, \r, \r\n, \u000A, \u000D, \u0085, \u2028, \u2029
  const lineBreakPatterns = [
    '\r\n',  // Windows换行符
    '\n',    // Unix/Linux换行符
    '\r',    // 旧Mac换行符
    '\u000A', // Line Feed
    '\u000D', // Carriage Return
    '\u0085', // Next Line (NEL)
    '\u2028', // Line Separator
    '\u2029'  // Paragraph Separator
  ]
  
  let firstLineIndex = -1
  let matchedBreak = ''
  
  // 查找第一个换行符
  for (const lineBreak of lineBreakPatterns) {
    const index = coreFieldName.indexOf(lineBreak)
    if (index !== -1 && (firstLineIndex === -1 || index < firstLineIndex)) {
      firstLineIndex = index
      matchedBreak = lineBreak
    }
  }
  
  // 如果找到换行符，只取第一行
  if (firstLineIndex !== -1) {
    const originalCore = coreFieldName
    coreFieldName = coreFieldName.substring(0, firstLineIndex).trim()
    console.log(`    检测到换行符 "${matchedBreak}" (编码: ${Array.from(matchedBreak).map(c => c.charCodeAt(0)).join(' ')}) 位置: ${firstLineIndex}`)
    console.log(`    提取第一行: "${originalCore.substring(0, Math.min(50, originalCore.length))}..." -> "${coreFieldName}"`)
  } else {
    console.log(`    未检测到换行符`)
  }
  
  console.log(`    提取后的核心字段名: "${coreFieldName}"`)
  
  // 处理冒号后的内容（如 "总负债:44" -> "总负债"）
  // 同时支持中文冒号（：）和英文冒号（:）
  const colonPatterns = [':', '：']
  for (const colon of colonPatterns) {
    const colonIndex = coreFieldName.indexOf(colon)
    if (colonIndex !== -1) {
      const beforeColon = coreFieldName.substring(0, colonIndex).trim()
      if (beforeColon) {
        const originalCore = coreFieldName
        coreFieldName = beforeColon
        console.log(`    检测到冒号 "${colon}" (编码: ${colon.charCodeAt(0)}) 位置: ${colonIndex}`)
        console.log(`    提取冒号前内容: "${originalCore}" -> "${coreFieldName}"`)
      }
    }
  }
  
  console.log(`    最终核心字段名: "${coreFieldName}"`)
  
  // 测试：直接检查同义词库
  console.log(`    测试同义词库:`)
  console.log(`      "资产总计" -> ${synonymMap.get('资产总计')}`)
  console.log(`      "资产总额" -> ${synonymMap.get('资产总额')}`)
  console.log(`      "${coreFieldName}" -> ${synonymMap.get(coreFieldName)}`)
  
  // 再尝试精确匹配（先用原始字段名）
  if (synonymMap.has(coreFieldName)) {
    const canonical = synonymMap.get(coreFieldName)!
    console.log(`    ✅ 同义词匹配成功: "${coreFieldName}" -> "${canonical}"`)
    return canonical
  }
  
  // 尝试去除空格和特殊字符后匹配
  const cleaned = coreFieldName.replace(/\s+/g, '').replace(/[^\u4e00-\u9fa5a-zA-Z0-9]/g, '')
  if (synonymMap.has(cleaned)) {
    const canonical = synonymMap.get(cleaned)!
    console.log(`    ✅ 清理后同义词匹配成功: "${cleaned}" -> "${canonical}"`)
    return canonical
  }
  
  console.log(`    ❌ 无同义词匹配，返回核心字段名: "${coreFieldName}"`)
  
  // 如果没有匹配到同义词，返回核心字段名
  return coreFieldName || fieldName
}

/**
 * 检查两个字段名称是否表示相同的含义
 * @param field1 字段名称1
 * @param field2 字段名称2
 * @returns 是否相同
 */
export function isSameField(field1: string, field2: string): boolean {
  const canonical1 = getCanonicalFieldName(field1)
  const canonical2 = getCanonicalFieldName(field2)
  
  // 如果标准名称相同，则表示同一含义
  if (canonical1 === canonical2) {
    return true
  }
  
  // 如果原始名称完全相同，也返回true
  if (field1.trim() === field2.trim()) {
    return true
  }
  
  return false
}

/**
 * 计算两个字段名称的相似度
 * @param field1 字段名称1
 * @param field2 字段名称2
 * @returns 相似度分数（0-1）
 */
export function calculateFieldSimilarity(field1: string, field2: string): number {
  const canonical1 = getCanonicalFieldName(field1)
  const canonical2 = getCanonicalFieldName(field2)
  
  // 如果标准名称相同，相似度为1
  if (canonical1 === canonical2) {
    return 1.0
  }
  
  // 计算编辑距离
  const str1 = field1.toLowerCase().trim()
  const str2 = field2.toLowerCase().trim()
  
  const editDistance = levenshteinDistance(str1, str2)
  const maxLen = Math.max(str1.length, str2.length)
  
  if (maxLen === 0) return 1.0
  
  return 1 - editDistance / maxLen
}

/**
 * 计算两个字符串的编辑距离（Levenshtein距离）
 */
function levenshteinDistance(str1: string, str2: string): number {
  const len1 = str1.length
  const len2 = str2.length
  
  const dp: number[][] = Array(len1 + 1)
    .fill(null)
    .map(() => Array(len2 + 1).fill(0))
  
  for (let i = 0; i <= len1; i++) dp[i][0] = i
  for (let j = 0; j <= len2; j++) dp[0][j] = j
  
  for (let i = 1; i <= len1; i++) {
    for (let j = 1; j <= len2; j++) {
      if (str1[i - 1] === str2[j - 1]) {
        dp[i][j] = dp[i - 1][j - 1]
      } else {
        dp[i][j] = Math.min(
          dp[i - 1][j] + 1,    // 删除
          dp[i][j - 1] + 1,    // 插入
          dp[i - 1][j - 1] + 1 // 替换
        )
      }
    }
  }
  
  return dp[len1][len2]
}
