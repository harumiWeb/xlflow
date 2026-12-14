package coordination

import (
	"fmt"

	"golang.org/x/sys/windows"
)

func validateCommonVolume(root string) error {
	value, err := windows.UTF16PtrFromString(root)
	if err != nil {
		return err
	}
	if windows.GetDriveType(value) != windows.DRIVE_FIXED {
		return fmt.Errorf("common coordination requires a fixed local Windows drive: %s", root)
	}
	return nil
}
