export async function resolve(specifier, context, nextResolve) {
  if (context.parentURL?.endsWith('.ts') && !/\.(?:js|mjs|cjs|ts|tsx|json)(?:\?|$)/.test(specifier)) {
    try {
      return await nextResolve(`${specifier}.ts`, context)
    } catch {
      // Let Node return its standard resolution error for non-TypeScript imports.
    }
  }
  return nextResolve(specifier, context)
}
