import { renderChartSvg } from './index';
import { createHash } from 'node:crypto';
import { markupCorpus } from './markupCorpus';

// The markup form of the renderer, which slides draws, is what it was before the sheets wiring (X11c): the output for each input of the corpus is pinned to the SHA-256 of what the renderer on master (e958ef62) wrote.
// The image form thins its text (40 category names, 24 legend entries); the markup form must not (a 60-category chart gave 67 <text> on master, 200 categories 207, 60 categories with 30 series 81).
const MASTER: Record<string, string> = {
  "column 1 categories": '1c9b9073b844d793df9536f31fde3888232993f350ec70ff84dbcd6024fe7e92',
  "column 3 categories": 'f85c9ca2e20f7b867c92681936689018fd568ba14f2be27fc284ce2d286bca8d',
  "column 39 categories": 'b1b0b5bbd417701dc36d97663bb9788484f18a3b21a42856e13b4c215bb0dfa4',
  "column 40 categories": 'fede3cd92173f3271b16aedf42cf4756d2d58709303df82971d967749976f337',
  "column 41 categories": '4d3e24ff3f5b07e1f5e58761c4d06df2cb6797146e8c4ae45509c408ef805f87',
  "column 60 categories": '4972fbfad6eb671461333eb78d2dde8bfc4e0032f71f62d3e1b0becf08e9e71a',
  "column 200 categories": 'e610e240213b8e76a669427bf9cee0f364cead7bce6b318bf219b439110e9407',
  "column 2500 categories": 'b58b57fc259a39a93a2cf259412a832adf8a61795e74e6347c6bc050eb0925d1',
  "column 1 series": 'd5d54e56dcf4534c822598f9b5811b3e9f59879aa63f22d8187691d211b8496e',
  "column 4 series": '040ddc987f95c66f169cd41ddfc1d893c6cc1c54da29694f571dee22e47c1bd0',
  "column 23 series": '2cb9768c658663661264da5796097f18e84089a678ef18c050692013cd7dcd75',
  "column 24 series": 'cc44099c1fd6e3f4e1b3051b5691343c538619d5ed7f0749a6c5df7167076b97',
  "column 25 series": '5985bd8bd6414dba9997df1993db884228b3ea946cbc76f05e697d83afac9949',
  "column 30 series": '106d43a25117df5a5448814eeaf9792d3dd1f2ecfd9b2e6726e2cfdc445bff1f',
  "column 64 series": '11261374b9f29d8ecb878a91b7e8de50f2741fc57fd2b05478b291a8cefdf888',
  "column 60 categories 30 series": '6b5471b8fa6825e8a3593a0b5554efcd167bf013a9da596d73d3f0e4bef94078',
  "column 200 categories without values": 'bcd3c0fff7615290625d903b83ef73e0ed91c9dea8c5a80fc57716779b91bb7a',
  "column gaps and span": 'bbfe8ec1d0cd83a9018b7d8fae0504a91f3a5ff81130175b0aba24478cf1f384',
  "column gaps and zero": 'bbfe8ec1d0cd83a9018b7d8fae0504a91f3a5ff81130175b0aba24478cf1f384',
  "column reversed fixed axis": '6db09b129a332d67c8c4bd8b2c7fb6e73c8bffe03c57fd81abeae9912b193d2d',
  "column no title no legend": '2ee4b74d984771f2b7cb6d034bfef7e0797adbe45ebdc04247989f7a424cc9e4',
  "column markup names": '33fd99be8840db199bed8c6cef687c08e4ab9a9035e0930598d2ad50240bc2a3',
  "column long names": 'a464a32f516c8a18096d256e40645ee1ab36186c481c4aa042748ad5bbc01b67',
  "column tiny canvas": '3b3d70d50f1b5d0ddf37a81324103b588b9a3b2c8f6c02855134a64904fb5292',
  "column large canvas": 'b0e69b14b963817cbcd9af4aa387e1f14b11cb61c64d97cf06cb5a25ae807751',
  "bar 1 categories": 'd1787de0683e391575880148cc3fe56df2f8d1ca42a4eba4a7f0f1067fb5b1ba',
  "bar 3 categories": '13a27b4041c46e762c51b4366cd8634d50c814cc2c40e35e237cb007bc71ffec',
  "bar 39 categories": '06e6a313cf0c4e183b15f08bfe41a15885186d6d0cc00995c368ab708c908650',
  "bar 40 categories": '16523bf4614a4880c80bd2f183aec98a9db7f368e7bba27067b87587e0cfd9de',
  "bar 41 categories": 'c93e5d846974009c4c6e36359fa1b7b58542882286154efaf70be327ebbe6357',
  "bar 60 categories": '254b0837aa373cd326f468a927196ab97b146a153d15357db7dc434d7e12f573',
  "bar 200 categories": '84149a494ed56985103933f75d7d321e62bb5ba1822b293a98999bf05da02b34',
  "bar 2500 categories": '9f5c192effc84d3af9db73c5511d184720f6f38e749bfc44966fa9884609d37f',
  "bar 1 series": '87ec78103028d67b5b7a61f151b02336dc64aa203d95b1cbcf79f7a4d0402af1',
  "bar 4 series": '3380140e107c25bb5105a30c0ab4a6233e6c7197e6afdb018cdf4447bbe00230',
  "bar 23 series": 'da2848b755cadea56bd8f4c2af484b407ccdee5c94ede6234fff34f95f8b74e4',
  "bar 24 series": '56f1ab9447c8bf4e9b877fa6283f1a9283048bab590f4da7b138447844bff528',
  "bar 25 series": '5c69f51553195fa4f6659697f3cb92e0e382fdb2da4be5e10d11a69c2eb9019e',
  "bar 30 series": '9dae3fc33dd8d564f6b1a165e19d3cdaf1bc3e9f3eaf56f44ca8dba5f2d83629',
  "bar 64 series": '1aa06afbe0591d88e6b8fc2c05189b72a048a48c786bdcaf0581fa42e113bbfc',
  "bar 60 categories 30 series": 'abba767ca477e699cfa9fd7abd41148019811fb73a5df68c15f1df2adff01b2c',
  "bar 200 categories without values": 'a6bf318d58e3ba6ac8f09906bb333e149a8c739731b0ce6b281d071a18da1869',
  "bar gaps and span": 'c07b3658403feb4c7a5b292a93fc4c83be6ae80e414c508a54402f71b62f825d',
  "bar gaps and zero": 'c07b3658403feb4c7a5b292a93fc4c83be6ae80e414c508a54402f71b62f825d',
  "bar reversed fixed axis": '66b14a6dc1c50b00583338ff48330763ca6ee346cb61c326e9de4acbc1294981',
  "bar no title no legend": '37ad14385e5b88295ca5452c25612f4643c2bfdb0329302a98e3816cba76387c',
  "bar markup names": '700a5e7c6ba4f140aae4f833ec4ccf0ae663fa7e78f493a91a9d134b3a9475d1',
  "bar long names": 'e4ef1427ff532bdc5e17f4ce71860d2a062751bb59a5de563e1e366c98cd76ee',
  "bar tiny canvas": '2bae66afc323c230fac22d2db667044e05cb1b523eacb9565423c987d4a06899',
  "bar large canvas": '419989a7e47cbb572b48a2644b367e47bfc65ccc094da233e8ae85ff502d067b',
  "line 1 categories": '62680c172502bfb373b83e5e037200f5a4e2fc82eaef7ec51773c72f5d0a6469',
  "line 3 categories": 'fee793c707da8bb415f6e655952a1da42ef083d4bc5fbcf99184c3047a7449be',
  "line 39 categories": '836c0320a6a48417d6959f6e8dd790cefe48af810caf80124e4f193d3985fa27',
  "line 40 categories": 'ec8142cc1d9ceadf0335ffb8d1b8a2c5bb6d5f73dec3102d21a2697d807a304a',
  "line 41 categories": 'f3325a805fd4cab89cd875a84b96780116257f9514720e2083355d26ec41df35',
  "line 60 categories": 'f3f4415df301b964138040381e7c963a6c0cb25eabbfd4fb1eb8bf984acb34db',
  "line 200 categories": '9facd051adde97e61b81c3f845c3a7b75e24ed1e0b9681e45bc5ee2d717dc38e',
  "line 2500 categories": '1b6b9ca66a1f5173c2d0757313d44dca3de0f199b9e4f713f1fc4fc77f4ab980',
  "line 1 series": '0be0308718a400d49467b2b0ce2d36f29abaa8bef582a8fdfdf6b65e54b825c7',
  "line 4 series": '95cf437e8ec7b653d8d93c24614ffd089313e8ba522c7badc6c98fd1cc312970',
  "line 23 series": 'fb33bd37fc149967c7f19b7003ecc4c9d32acbfa3ec9bf0e385346f694971603',
  "line 24 series": '9303dee5e736e9a9ba500319cc6443e594ec08d623c9ef8e71bc27729c9b0f23',
  "line 25 series": '42be64e91c9ee692f81d4f9f03030310b20044bd1ab7a8777b5350b91e14df25',
  "line 30 series": 'ad33fbcaae7460db7ccc0a10f16d512525d924f59137c70084a5259973310982',
  "line 64 series": '29950074e8319089d25b459735c84a5eae190d756126623880f4fe044244d378',
  "line 60 categories 30 series": 'ebee942e1618528a2e74a10000aa35d655b686bcbf286b2ec027bba4fcb3a069',
  "line 200 categories without values": '0b0357b0b228a61f4c7012d96b58b07fa0eb6f225cda3473e020528ab8e9983b',
  "line gaps and span": 'aff44704c9e432912a096958d6caa8ae7c94b570931b860d14f8e109e8de7097',
  "line gaps and zero": 'fbbe1359529942198651bc494da44c2cc404eff695ca2a93b2c6179483ff8b67',
  "line reversed fixed axis": 'cb2b2b12ba27c1c78f7c753007c203ce1ad12f8e378e6f823d64736f81846df2',
  "line no title no legend": '78f3a7c6c53a70a9ec175d99833948c95eb1dd3640915f09d2263ff14be2489b',
  "line markup names": 'e2f660fda9034c9c92a0fb554cfe8e107e3a56c2b7d43f81e5bb3c8c7927966d',
  "line long names": 'cc8cf101cabb888a34ef110eaab233e7007a839c7c9e2482874ce416c0223cf1',
  "line tiny canvas": 'b6eaa1a1288c256b24705983c2d22eb8f74983ea7f98ebc4c0aa2746ae705772',
  "line large canvas": '18bbbf1b4690bddd82f1d08102cbbe38713031fb41442ec9d57afd5c494de457',
  "pie 1 slices": 'f789cc3ac6f48b31f4367dc1aebb2b702df88c1451becefdc2c02a8eb282adad',
  "pie 3 slices": 'b0cb6bb03c04871f4b051df8af72c96555858ea4889b0f04dda0195bd72643e0',
  "pie 24 slices": '797f06463c3d39d969c0c7018aaf3efb65efdee9c7579d6d80a2119bfdac7df7',
  "pie 25 slices": 'a90fa14dc743a87217e636d1b6d1fb8fc373cd4ced47a0106db1f8850a8043ba',
  "pie 30 slices": 'ddbe43c61d208024f65585480c3498ced15834ec915eecb09372b47499086fc0',
  "pie 60 slices": '663934ceeb2a8fb749460e10d5d63e67befd39153c3eef47edb8943e2d19eb3b',
  "pie 200 slices": 'faa942e17201fffea4b3cbe57a47d1495cfa4b23a5bdd177daf7f5c9bd3447fc',
  "pie one slice": 'e6f97f16689b9279b56e6be1b312fa89ec299ee03c6197548d785be0110fc4ba',
  "pie no data": '3231a6e7ce965f8adf53d8270d11692f858630575083c755dc997b0b4b203c76',
  "pie negative": 'b295aed61b2242c52ec5c512bb5400e814bfc307636dd3d4e916afeceea4e37e',
  "empty series": '614a02f80e9fc5a98e8003c389a797320d94eb6398ce075891652978b657a731',
};

describe('renderChartSvg (the markup form slides draws) is byte for byte what it was on master', () => {
  const corpus = markupCorpus();

  it('the corpus is the one the hashes were taken from', () => {
    expect(corpus.map((c) => c.name).sort()).toEqual(Object.keys(MASTER).sort());
  });

  it.each(corpus.map((c) => [c.name, c] as const))('%s', (name, c) => {
    expect(createHash('sha256').update(renderChartSvg(c.data, c.options)).digest('hex')).toBe(MASTER[name]);
  });

  it('keeps every category name and legend entry the thinning of the image form would cut', () => {
    const texts = (name: string): number => {
      const c = corpus.find((x) => x.name === name) as (typeof corpus)[number];
      return (renderChartSvg(c.data, c.options).match(/<text /g) ?? []).length;
    };
    expect(texts('column 60 categories')).toBe(67);
    expect(texts('column 200 categories')).toBe(207);
    expect(texts('column 60 categories 30 series')).toBe(81);
  });
});
