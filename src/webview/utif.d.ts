// Minimal typings for the parts of UTIF the TIFF preview uses.
declare module "utif" {
  /** One decoded IFD. Tags are exposed as `t<code>` arrays; `data` appears after decodeImage. */
  export interface IFD {
    width: number;
    height: number;
    data: Uint8Array;
    [tag: string]: any;
  }
  export function decode(buffer: ArrayBuffer): IFD[];
  export function decodeImage(buffer: ArrayBuffer, ifd: IFD, ifds?: IFD[]): void;
  export function toRGBA8(ifd: IFD): Uint8Array;
  const UTIF: { decode: typeof decode; decodeImage: typeof decodeImage; toRGBA8: typeof toRGBA8 };
  export default UTIF;
}
