import argparse

from .renderer import render_presentation


def main(argv=None):
    p = argparse.ArgumentParser(description="Render pptx slides as png images")
    p.add_argument("pptx")
    p.add_argument("output_dir")
    p.add_argument("--width", type=int, default=1920, help="image width in pixels")
    p.add_argument("--no-layout", action="store_true",
                   help="remove slide master/layout decoration and theme colors")
    p.add_argument("--greyscale", action="store_true", help="save greyscale images")
    args = p.parse_args(argv)
    for path in render_presentation(args.pptx, args.output_dir, width=args.width,
                                    keep_layout=not args.no_layout, greyscale=args.greyscale):
        print(path)


if __name__ == "__main__":
    main()
