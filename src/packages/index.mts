// Packages: OpcPackage and the three Office kinds. Importing this module registers all four.
export { OpcPackage, type PackageSource, type PackageWarning, type Repaired } from './OpcPackage.mjs';
export { WordprocessingMLPackage, type PageSizePaper, type CreatePackageOptions } from './WordprocessingMLPackage.mjs';
export type { DocumentLanguages } from '../model/language.mjs';
export {
  PresentationMLPackage, createSlideSize,
  type SlideSizesWellKnown, type CreatePresentationOptions,
} from './PresentationMLPackage.mjs';
export { SpreadsheetMLPackage } from './SpreadsheetMLPackage.mjs';
export { registerPackageClass, createPackageForContentType, type PackageConstructor } from './registry.mjs';
