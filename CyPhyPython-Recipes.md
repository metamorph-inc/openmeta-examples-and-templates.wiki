# Processing Models
## Calling the Elaborator from Python
    def elaborate(focusObject):
        import win32com.client.dynamic
        elaborate = win32com.client.dynamic.Dispatch("MGA.Interpreter.CyPhyElaborateCS")
        succeeded = elaborate.RunInTransaction(focusObject.convert_udm2gme().Project, focusObject.convert_udm2gme(), win32com.client.dynamic.Dispatch("Mga.MgaFCOs"), 128)
        if not succeeded:
            log("Warning: elaborator failed")

# Creating Models
## Mapping CyPhy classes to Python classes
    CyPhy = udm.map_uml_names(focusObject.type.parent)

## Creating objects in a CyPhy model
    udm.Object.create(CyPhy.Component, parent)
where `CyPhy.Component` is the type of the object you want to create, and `parent` is the component's parent object.

## Connecting objects
    conn = udm.Object.create(CyPhy.ValueFlow, parent)
    param = [p for p in focusObject.children() if p.type.name =='Parameter']
    param = param[0]
    prop = [p for p in focusObject.children() if p.type.name == 'Property']
    prop = prop[0]
    conn.srcValueFlow = param
    conn.dstValueFlow = prop
where `CyPhy.ValueFlow` is the type of the connection you want to create, and `parent` is the connection's parent object.

`(src,dst)ValueFlow` should match the role name of the connection's end point.  This should probably match the connection type name; you can verify in `CyPhyML_udm.xml`.