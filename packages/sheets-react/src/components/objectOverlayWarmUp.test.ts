describe('ObjectOverlay starts the warm-up of the first paint of an arc and a clip', () => {
  afterEach(() => jest.restoreAllMocks());
  it('asks the rasteriser of the page for it once when it is loaded, and not again when it is required again', () => {
    let calls = 0;
    jest.isolateModules(() => {
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      const { SvgRasters } = require('./svgRaster') as typeof import('./svgRaster');
      jest.spyOn(SvgRasters.prototype, 'warmUp').mockImplementation(() => (calls++, Promise.resolve()));
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      require('./ObjectOverlay');
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      require('./ObjectOverlay');
    });
    expect(calls).toBe(1);
  });
});
