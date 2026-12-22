package com.juristas;

/**
 * Team color palette for Juristas Site.
 * Colors: blue, black, white.
 */
public final class Colors {

    private Colors() {
        // utility class, not instantiable
    }

    public static final String BLUE_HEX   = "#003366";
    public static final String BLACK_HEX  = "#0A0A0A";
    public static final String WHITE_HEX  = "#FFFFFF";

    public static final int[] BLUE_RGB   = {0, 51, 102};
    public static final int[] BLACK_RGB  = {10, 10, 10};
    public static final int[] WHITE_RGB  = {255, 255, 255};

    public static String blue()   { return BLUE_HEX; }
    public static String black()  { return BLACK_HEX; }
    public static String white()  { return WHITE_HEX; }
}
