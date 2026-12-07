"""用通道残差定位贴片，只清除背景上的局部装饰。"""
from clean_bg import main


if __name__ == "__main__":
    main(tight=True)
