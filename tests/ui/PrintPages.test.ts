import { afterEach, describe, expect, it, vi } from "vitest";
import { PageSetup } from "../../src/render/page/PageSetup";
import { printImages } from "../../src/ui/workspace/PrintPages";

function mixed() {
  const setup = new PageSetup({ width: 600, height: 900 });
  setup.addPage(new PageSetup({ width: 600, height: 900 }));
  setup.addPage(new PageSetup({ width: 900, height: 600 }));
  return setup;
}

describe("逐页打印", () => {
  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("浏览器不支持混合纸型时可取消，不创建打印框架", async () => {
    vi.stubGlobal("CSS", { supports: () => false });
    const confirm = vi.spyOn(window, "confirm").mockReturnValue(false);
    await printImages(["a", "b"], mixed());
    expect(confirm).toHaveBeenCalledOnce();
    expect(document.querySelector("iframe")).toBeNull();
  });

  it("按最宽及最高纸张创建预览，页面加载失败会清理并报告错误", async () => {
    vi.stubGlobal("CSS", { supports: () => true });
    const pending = printImages(["a", "b"], mixed());
    const frame = document.querySelector("iframe")!;
    expect(frame.style.width).toBe("900px");
    expect(frame.style.height).toBe("900px");
    const images = Array.from(frame.contentDocument!.querySelectorAll("img"));
    expect(images.map(i => i.className)).toEqual(["paper0", "paper1"]);
    const rejected = expect(pending).rejects.toBeDefined();
    images.forEach(i => i.dispatchEvent(new Event("error")));
    await rejected;
    expect(frame.isConnected).toBe(false);
  });
});
