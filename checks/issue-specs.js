"use strict";
/**
 * issue-specs.js（公文四类）—— 来源：huanghe-brand/lib/issue-specs.js 的公文组。
 * 改那边之前先看这里：两仓各持一份，同步时以品牌仓为准（2026-12-12 立）。
 * 公文档的形状大半由 GB/T 9704 定死，这里只收本仓要验的几项。
 */
const SPECS = {
  报告: { address: "公文", closing: ["特此报告"], closingPos: "any", pages: [1, 30], require: [] },
  请示: { address: "公文", closing: ["妥否，请批示", "请批示"], closingPos: "any", pages: [1, 6], require: [] },
  函: { address: "公文", closing: ["特此函商", "特此函复"], closingPos: "any", pages: [1, 5], require: [] },
  纪要: { address: "公文", closing: null, pages: [1, 10], require: [] },
};
module.exports = { SPECS };
