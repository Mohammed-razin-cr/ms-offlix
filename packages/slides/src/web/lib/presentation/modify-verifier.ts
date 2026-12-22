/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A deck's password to modify (`p:modifyVerifier`, `app/services/file_adapters/pptx/modify_verifier`): advisory, as
 * PowerPoint's. The password is hashed here and never leaves the browser; the server stores the verifier's
 * attributes and never treats them as an authorization. A reader without the password reads the deck read-only and
 * can still download a copy.
 *
 * The hash is [MS-OFFCRYPTO] §2.4.2.4's ISO write-protection method, the one Excel's sheet protection uses: the
 * shared `lib/spreadsheet/protection-password` computes and checks it. A new password gets the form PowerPoint for
 * Windows writes (rsaAES, SHA-512 = cryptAlgorithmSid 14, a 16-byte salt, spinCount 100000); a file's own verifier --
 * PowerPoint for Mac's SHA-1 (sid 4), or the strict algorithmName / hashValue / saltValue / spinValue form -- is
 * checked as it is and kept byte for byte.
 */

import {
  checkProtectionPasswordHash,
  createProtectionPasswordHash,
  type ProtectionPasswordHash,
  type ProtectionPasswordHashCheck,
} from "@mrnote/core/web/lib/spreadsheet/protection-password.ts";

/** The page's `modifyVerifier`: its attributes in the file's order. */
export interface DeckModifyVerifier {
  readonly attributes: readonly (readonly [string, string])[];
}

/** ECMA-376 ST_AlgorithmSid -> the hash it names. */
const ALGORITHM_SIDS: Readonly<Record<string, string>> = {
  "1": "MD2", "2": "MD4", "3": "MD5", "4": "SHA-1", "12": "SHA-256", "13": "SHA-384", "14": "SHA-512",
};

export function readDeckModifyVerifier(value: unknown): DeckModifyVerifier | null {
  if (!value || typeof value !== "object") return null;
  const attributes = (value as { attributes?: unknown }).attributes;
  if (!Array.isArray(attributes)) return null;
  const pairs: [string, string][] = [];
  for (const item of attributes) {
    if (!Array.isArray(item) || item.length !== 2 || typeof item[0] !== "string" || typeof item[1] !== "string") return null;
    pairs.push([item[0], item[1]]);
  }
  return { attributes: pairs };
}

/** The verifier as the shared ISO hash check reads it, or null when it is not one this browser can read. */
export function deckModifyVerifierHash(verifier: DeckModifyVerifier): ProtectionPasswordHash | null {
  const attribute = (name: string) => verifier.attributes.find(([key]) => key === name)?.[1];
  const strict = attribute("algorithmName");
  const algorithmName = strict ?? ALGORITHM_SIDS[attribute("cryptAlgorithmSid") ?? ""];
  const hashValue = strict ? attribute("hashValue") : attribute("hashData");
  const saltValue = strict ? attribute("saltValue") : attribute("saltData");
  const spin = Number(strict ? attribute("spinValue") : attribute("spinCount"));
  if (!algorithmName || !hashValue || saltValue === undefined || !Number.isInteger(spin) || spin < 0) return null;
  return { algorithmName, hashValue, saltValue, spinCount: spin };
}

/** Whether `password` is the deck's password to modify. */
export async function checkDeckModifyPassword(
  password: string,
  verifier: DeckModifyVerifier,
): Promise<ProtectionPasswordHashCheck> {
  const hash = deckModifyVerifierHash(verifier);
  if (!hash) return "unsupported-algorithm";
  return checkProtectionPasswordHash(password, hash);
}

/** A new password's verifier, in the form PowerPoint for Windows writes. */
export async function createDeckModifyVerifier(
  password: string,
  options: { salt?: Uint8Array } = {},
): Promise<DeckModifyVerifier> {
  const hash = await createProtectionPasswordHash(password, options);
  return {
    attributes: [
      ["cryptProviderType", "rsaAES"],
      ["cryptAlgorithmClass", "hash"],
      ["cryptAlgorithmType", "typeAny"],
      ["cryptAlgorithmSid", "14"],
      ["spinCount", String(hash.spinCount)],
      ["saltData", hash.saltValue],
      ["hashData", hash.hashValue],
    ],
  };
}
