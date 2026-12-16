declare module "utif2" {
	export interface IFD {
		width: number;
		height: number;
		data?: Uint8Array;
		isLE?: boolean;
		subIFD?: IFD[];
		t256?: number[];
		t257?: number[];
		t258?: number[];
		t259?: number[];
		t262?: number[];
		t273?: number[];
		t277?: number[];
		t278?: number[];
		t279?: number[];
		t282?: Array<[number, number]>;
		t283?: Array<[number, number]>;
		t296?: number[];
		[tag: string]: unknown;
	}

	export interface DecodeOptions {
		parseMN?: boolean;
		debug?: boolean;
	}

	const UTIF: {
		decode(buffer: ArrayBuffer | Uint8Array, options?: DecodeOptions): IFD[];
		decodeImage(buffer: ArrayBuffer | Uint8Array, ifd: IFD, ifds?: IFD[]): void;
		toRGBA8(ifd: IFD): Uint8Array;
		encodeImage(
			rgba: ArrayBufferView | ArrayBuffer,
			width: number,
			height: number,
			metadata?: Record<string, unknown>
		): ArrayBuffer;
		encode(ifds: Record<string, unknown>[]): ArrayBuffer;
	};

	export default UTIF;
}
