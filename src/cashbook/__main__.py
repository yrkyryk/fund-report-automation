import sys

if len(sys.argv) > 1:
    from cashbook.cli import main

    sys.exit(main())
else:
    from cashbook.gui import main

    main()
