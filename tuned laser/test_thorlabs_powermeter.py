import argparse
import statistics
import sys
import time


def connect_instrument(resource_name: str):
    try:
        import pyvisa
    except Exception as exc:
        raise RuntimeError(
            "Missing dependency pyvisa. Install with: pip install pyvisa pyvisa-py"
        ) from exc

    rm = pyvisa.ResourceManager()
    resources = rm.list_resources()
    if not resources:
        raise RuntimeError("No VISA devices found.")

    if resource_name:
        inst = rm.open_resource(resource_name)
    else:
        # Default: choose first VISA resource if none is specified
        inst = rm.open_resource(resources[0])

    inst.timeout = 5000
    return rm, resources, inst


def safe_query(inst, command: str, fallback: str = "N/A") -> str:
    try:
        return inst.query(command).strip()
    except Exception:
        return fallback


def measure_power_series(inst, samples: int, delay_s: float):
    values = []
    for idx in range(samples):
        raw = inst.query("MEAS:POW?").strip()
        power_w = float(raw)
        values.append(power_w)
        print(f"{idx + 1:03d}: {power_w:.6e} W")
        if idx < samples - 1:
            time.sleep(delay_s)
    return values


def main():
    parser = argparse.ArgumentParser(
        description="Diagnostic check for Thorlabs powermeter (VISA/SCPI)."
    )
    parser.add_argument(
        "--resource",
        default="",
        help="VISA resource string, e.g. USB0::0x1313::0x8078::P0000001::INSTR",
    )
    parser.add_argument("--samples", type=int, default=20, help="Number of power readings.")
    parser.add_argument("--delay", type=float, default=0.2, help="Delay between samples (s).")
    parser.add_argument(
        "--stdev-max",
        type=float,
        default=None,
        help="Optional pass criterion: max allowed standard deviation in W.",
    )
    args = parser.parse_args()

    if args.samples < 2:
        print("Use at least 2 samples for a proper stability check.")
        sys.exit(2)

    rm = None
    inst = None
    try:
        rm, resources, inst = connect_instrument(args.resource)
        print("VISA resources found:")
        for r in resources:
            print(f"  - {r}")

        print("\nConnected to:")
        print(f"  Resource: {getattr(inst, 'resource_name', 'Unknown')}")
        print(f"  IDN     : {safe_query(inst, '*IDN?')}")
        print(f"  Sensor  : {safe_query(inst, 'SYST:SENS:IDN?')}")

        # Try enabling auto range; ignore if model doesn't support this command.
        try:
            inst.write("POW:RANG:AUTO ON")
        except Exception:
            pass

        print("\nReading power samples...")
        values = measure_power_series(inst, samples=args.samples, delay_s=args.delay)

        avg = statistics.mean(values)
        stdev = statistics.stdev(values)
        minimum = min(values)
        maximum = max(values)

        print("\nStatistics:")
        print(f"  Mean  : {avg:.6e} W")
        print(f"  Stdev : {stdev:.6e} W")
        print(f"  Min   : {minimum:.6e} W")
        print(f"  Max   : {maximum:.6e} W")

        if args.stdev_max is not None:
            if stdev <= args.stdev_max:
                print("\nRESULT: PASS (stability criterion met)")
                sys.exit(0)
            print("\nRESULT: FAIL (stability criterion not met)")
            sys.exit(1)

        print("\nRESULT: PASS (communication and measurement successful)")
    except Exception as exc:
        print(f"\nRESULT: FAIL ({exc})")
        sys.exit(1)
    finally:
        if inst is not None:
            try:
                inst.close()
            except Exception:
                pass
        if rm is not None:
            try:
                rm.close()
            except Exception:
                pass


if __name__ == "__main__":
    main()
