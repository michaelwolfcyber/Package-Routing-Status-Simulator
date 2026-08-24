# WGUPS Routing Program

A Python application for planning delivery routes for the WGUPS package dataset.

I built this project to work with a real-world-style routing problem: a group of packages has to be delivered to different addresses while following package requirements and delivery constraints. The program loads the package and distance data, determines delivery routes, and provides delivery information that can be used to check whether the packages were delivered correctly and on time.

This repository contains the project code and supporting files I used while developing and documenting the application.

## What the program does

The program is designed to:

- Load package information and delivery requirements.
- Work with the provided address and distance data.
- Build delivery routes for the available trucks.
- Track package delivery status.
- Calculate route distance and delivery timing.
- Allow package information to be looked up during execution.
- Account for package-specific constraints when building routes.

The main goal was to turn the raw package and distance data into something the program could actually use to make routing decisions.

## Project structure

The exact files may vary slightly depending on the version of the project, but the important pieces are organized around:

- **Python source files** — routing logic, package handling, truck information, and program execution.
- **Package data** — the package information used by the program.
- **Distance/address data** — the locations and distances used when calculating routes.
- **Documentation** — supporting material explaining the project and its design.

## Requirements

You will need:

- Python 3.9 or newer
- A terminal or command prompt
- The files included in this repository

The project does not require a database or external service.

## How to run it

### 1. Clone the repository

```bash
git clone https://github.com/michaelwolfcyber/WGUPS-Routing-Program.git
cd WGUPS-Routing-Program
```

If you downloaded the repository as a ZIP instead, extract it and open a terminal in the extracted project folder.

### 2. Check your Python version

```bash
python --version
```

On some systems, you may need:

```bash
python3 --version
```

### 3. Run the program

Start the main Python file included in the repository. If the main file is named `main.py`, run:

```bash
python main.py
```

On macOS/Linux, this may be:

```bash
python3 main.py
```

If your copy of the project uses a different entry-point filename, run that Python file instead.

### 4. Use the program

The program will load the package and distance data and then present the available options through the console.

The interface allows you to look up package information and review delivery results after the routes have been calculated.

## How the routing works

The project uses a greedy routing approach. Instead of trying every possible combination of stops, the program makes a locally efficient choice from the stops that are currently available.

At a high level, the process is:

1. Load the package and address information.
2. Resolve package addresses to their corresponding locations.
3. Account for package requirements and restrictions.
4. Assign packages to trucks.
5. Build routes based on the available delivery locations.
6. Select the next appropriate delivery stop.
7. Update the truck's location, mileage, and time.
8. Record the resulting package delivery status.

This approach keeps the problem manageable while still producing practical delivery routes.

## Why I built it this way

A brute-force solution would become impractical as the number of delivery locations increases. A greedy approach provides a reasonable balance between route quality and computational complexity.

One of the more interesting parts of the project was dealing with the fact that the routing problem isn't just about finding the shortest distance. Package constraints, truck capacity, delayed packages, and delivery requirements all affect what counts as a valid route.

## Example workflow

A typical run looks roughly like this:

```text
Load package data
       ↓
Load distance/address data
       ↓
Assign packages to trucks
       ↓
Build delivery routes
       ↓
Deliver packages
       ↓
Track mileage and delivery times
       ↓
Query package status
```

## Skills demonstrated

This project demonstrates experience with:

- Python
- Object-oriented programming
- Data structures
- Algorithm design
- Greedy algorithms
- File/data processing
- Route optimization
- Constraint handling
- Debugging and testing
- Working with real-world-style datasets

## Notes

This repository is presented as a portfolio version of the project. Course-specific identifiers and personal student information have been removed.

The project data and any materials supplied as part of the original educational assignment may be subject to their original terms and restrictions. The MIT License in this repository applies to my original code and documentation, not to third-party or educational materials that I do not own.

## License

The original code and documentation in this repository are licensed under the MIT License. See [`LICENSE`](LICENSE) for the full license text.

---

**Author:** michaelwolfcyber
