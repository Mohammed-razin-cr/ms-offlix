/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// lib/databases/personal-view.ts is part of MR Note, not of the open-source editors. This
// stand-in exports what the editors import from it and does nothing; a host
// that has the feature provides it through the host adapter instead.
/* eslint-disable */
import { inertClass, inertComponent, inertFunction, inertHook, inertValue } from "@mrnote/core/host/inert.ts";

export type PersonalGridTable = any;
export const gridPersonalKey: any = inertFunction("lib/databases/personal-view.ts#gridPersonalKey", "string");
export type gridPersonalKey = any;
export const loadPersonal: any = inertFunction("lib/databases/personal-view.ts#loadPersonal", "promise");
export type loadPersonal = any;
export const watchPersonal: any = inertFunction("lib/databases/personal-view.ts#watchPersonal", "unsubscribe");
export type watchPersonal = any;
export const writePersonal: any = inertFunction("lib/databases/personal-view.ts#writePersonal", "void");
export type writePersonal = any;
