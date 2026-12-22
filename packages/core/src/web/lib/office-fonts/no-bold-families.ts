/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Measured typesetting data, part of a free compiled component of MR Office
// and not open source. This is the list the open-source editors were first
// published with: the Office families with no bold face of their own, whose
// bold is emboldened from the regular.

export const NO_BOLD_FAMILIES: ReadonlySet<string> = new Set([
  "Abadi MT Condensed Extra Bold", "Arial Rounded MT Bold", "Avenir Next LT Pro Demi", "Baskerville Old Face", "Batang",
  "BatangChe", "Bauhaus 93", "Bernard MT Condensed", "Bookshelf Symbol 7", "Braggadocio",
  "Britannic Bold", "Cambria Math", "Century", "Colonna MT", "Cooper Black",
  "Copperplate Gothic Bold", "Curlz MT", "Desdemona", "Dotum", "DotumChe", "Edwardian Script ITC",
  "FangSong", "Franklin Gothic Book", "Franklin Gothic Demi", "Franklin Gothic Demi Cond",
  "Franklin Gothic Heavy", "Gabriola", "Gill Sans MT Condensed", "Gill Sans MT Ext Condensed Bold",
  "Gill Sans Ultra Bold", "Gloucester MT Extra Condensed", "Gulim", "GulimChe", "Gungsuh",
  "GungsuhChe", "HGGothicE", "HGMaruGothicMPRO", "HGMinchoE", "HGPGothicE", "HGPMinchoE",
  "HGPSoeiKakugothicUB", "HGP創英角ｺﾞｼｯｸUB", "HGP明朝E", "HGPｺﾞｼｯｸE", "HGSGothicE", "HGSMinchoE",
  "HGSSoeiKakugothicUB", "HGSoeiKakugothicUB", "HGS創英角ｺﾞｼｯｸUB", "HGS明朝E", "HGSｺﾞｼｯｸE",
  "HG丸ｺﾞｼｯｸM-PRO", "HG創英角ｺﾞｼｯｸUB", "HG明朝E", "HGｺﾞｼｯｸE", "Haettenschweiler", "Harrington",
  "Helvetica Neue Condensed",
  "Imprint MT Shadow", "KaiTi", "Kino MT", "Lucida Blackletter", "Lucida Calligraphy",
  "Lucida Console", "Lucida Handwriting", "Lucida Sans Unicode", "MS Gothic", "MS Mincho",
  "MS PGothic", "MS PMincho", "MS Reference Sans Serif", "MS Reference Specialty", "MS UI Gothic",
  "MT Extra", "Marlett", "Matura MT Script Capitals", "Microsoft Himalaya", "Microsoft Yi Baiti",
  "MingLiU", "MingLiU-ExtB", "MingLiU_HKSCS", "MingLiU_HKSCS-ExtB", "Mistral", "Modern No. 20", "Monaco",
  "Mongolian Baiti", "Monotype Corsiva", "Monotype Sorts", "NSimSun", "Nyala", "Onyx", "PMingLiU",
  "PMingLiU-ExtB", "STHupo", "STLiti", "STXingkai", "STXinwei", "STZhongsong", "Segoe UI Historic",
  "Segoe UI Symbol", "SimHei", "SimSun", "SimSun-ExtB", "Stencil", "Symbol",
  "Tw Cen MT Condensed Extra Bold", "Webdings", "Wide Latin", "Wingdings", "Wingdings 2",
  "Wingdings 3", "仿宋", "华文中宋", "华文新魏", "华文琥珀", "华文行楷", "华文隶书", "宋体", "新宋体", "新細明體", "新細明體-ExtB",
  "楷体", "細明體", "細明體-ExtB", "細明體_HKSCS", "細明體_HKSCS-ExtB", "黑体", "굴림", "굴림체", "궁서", "궁서체", "돋움",
  "돋움체", "바탕", "바탕체", "ＭＳ ゴシック", "ＭＳ 明朝", "ＭＳ Ｐゴシック", "ＭＳ Ｐ明朝",
].map((family) => family.toLowerCase()));

export function officeFaceHasNoBold(family: string | null | undefined): boolean {
  return typeof family === "string" && NO_BOLD_FAMILIES.has(family.trim().toLowerCase());
}
