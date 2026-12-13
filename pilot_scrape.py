"""Trial collection: ten products, shared parser, separate results."""
import full_scrape as fs
from local_runtime import DATA_DIR


def main(limit=10, progress=None):
    fs.set_output_dir(DATA_DIR / "pilot")
    try:
        return fs.main(limit=limit, progress=progress)
    finally:
        fs.set_output_dir(DATA_DIR / "full")


if __name__ == "__main__":
    main()
