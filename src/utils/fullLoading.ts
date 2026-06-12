import { ElLoading } from 'element-plus';

let loadingInstance: ReturnType<typeof ElLoading.service>;
/**
 * @description 开启 Loading
 * */
const fullStartLoading = (text: any) => {
  loadingInstance = ElLoading.service({
    fullscreen: true,
    text,
    customClass: 'el__loading',
    background: 'rgba(0, 0, 0, 0.5)',
    body: true,
  });
};

/**
 * @description 结束 Loading
 * */
const fullEndLoading = () => {
  loadingInstance.close();
};

/**
 * @description 显示全屏加载
 * */
let needLoadingRequestCount = 0;
export const startLoading = (text: any = '正在加载，请稍等...') => {
  if (needLoadingRequestCount === 0) {
    fullStartLoading(text);
  }
  needLoadingRequestCount++;
};

/**
 * @description 隐藏全屏加载
 * */
export const endLoading = () => {
  if (needLoadingRequestCount <= 0) return;
  needLoadingRequestCount--;
  if (needLoadingRequestCount === 0) {
    fullEndLoading();
  }
};