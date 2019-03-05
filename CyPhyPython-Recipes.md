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

# Reading models
## Determining if an object is an association (connection)
    def is_object_association(o):
        if o.type.association:
            return True
        else:
            return False

## Determining objects at each end of an association
    def get_association_ends(o):
        src_obj = getattr(o, o.type.association.children()[0].name)
        dst_obj = getattr(o, o.type.association.children()[1].name)

        return (src_obj, dst_obj)

## Enumerating object attributes
    def list_object_attributes(o):
        def list_class_attributes(class_):
            attributes_set = set()
            attributes = class_.children(child_type=Uml.Attribute)
            if attributes:
                for attribute in attributes:
                    attributes_set.add(attribute.name)

            if class_.baseTypes:
                for base_type in class_.baseTypes:
                    attributes_set |= list_class_attributes(base_type)

            return attributes_set

        attribute_values = {}

        for attribute_name in list_class_attributes(o.type):
            attribute_values[attribute_name] = o.attr(str(attribute_name))
        return attribute_values