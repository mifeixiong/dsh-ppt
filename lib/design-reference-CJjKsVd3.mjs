import { readFile } from "node:fs/promises";
import { dirname } from "node:path";
import { fileURLToPath } from "node:url";
//#region src/design-reference.ts
const path = fileURLToPath(new URL("../skills/dsh-ppt-design-reference/SKILL.md", import.meta.url));
const DESIGN_REFERENCE_NAME = "dsh-ppt-design-reference";
const name = DESIGN_REFERENCE_NAME;
const provider = "dsh-ppt";
const bundledRank = 600;
async function readDesignReference(signal) {
	const markdown = await readFile(path, {
		encoding: "utf8",
		signal
	});
	const header = /^---\r?\nname: dsh-ppt-design-reference\r?\ndescription: ([^\r\n]+)\r?\n---\r?\n/u.exec(markdown);
	if (header === null) return void 0;
	return {
		description: header[1].trim(),
		content: markdown.slice(header[0].length).trim()
	};
}
function summary(description) {
	return {
		name,
		description,
		path,
		provider,
		source: "bundled",
		invocation: {
			modelInvocable: true,
			userInvocable: true
		},
		resourceBase: {
			kind: "directory",
			path: dirname(path)
		}
	};
}
function createProvider() {
	return {
		name: provider,
		async list({ signal }) {
			const reference = await readDesignReference(signal);
			if (reference === void 0) return [];
			return [{
				...summary(reference.description),
				rank: bundledRank,
				locator: path
			}];
		},
		async get(candidate, { signal }) {
			if (candidate.name !== name || candidate.locator !== path) return void 0;
			const reference = await readDesignReference(signal);
			return reference && {
				...summary(reference.description),
				content: reference.content
			};
		}
	};
}
function registerDesignReference(ctx) {
	ctx.inject(["skills"], (inner) => {
		inner.skills.registerProvider(createProvider);
	});
}
//#endregion
export { readDesignReference as n, registerDesignReference as r, DESIGN_REFERENCE_NAME as t };

//# sourceMappingURL=design-reference-CJjKsVd3.mjs.map