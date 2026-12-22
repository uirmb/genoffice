import { convertPptToPptx } from '@genoffice/ppt2pptx'
import { convertOdpToPptx } from '@genoffice/odf2ooxml'

async function convert(name: string, bytes: Uint8Array) {
  if (/\.ppt$/i.test(name)) return (await convertPptToPptx(bytes)).bytes
  return (await convertOdpToPptx(bytes)).pptx
}
self.onmessage = ({ data }: MessageEvent<{ name: string; bytes: ArrayBuffer }>) => {
  void convert(data.name, new Uint8Array(data.bytes))
    .then((bytes) => self.postMessage(bytes))
    .catch((error) => self.postMessage(String(error)))
}
